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

Private Function YesNo(ByVal value As Boolean) As String
3364     If value Then
3365         YesNo = "True"
    Else
3367         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3376     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3378     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3380     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3381     If selected Or after = before + 1 Then
3382         If Not selected Then
3383             RecordMitigation "feature-select2-false-but-selected", True, True
3384             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3386         Exit Sub
    End If
3388     If Len(byNameType) > 0 Then
3389         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3391         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3393         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3394             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3395             Exit Sub
        End If
    End If
3398     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3404     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3405     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3407         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3409         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3411         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3412         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3413         If grew = 1 Then
3414             If i > 0 Then
3415                 RecordMitigation "start-point-select-type", True, True
3416                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3418             SelectStartPoint = CStr(kinds(i))
3419             Exit Function
        End If
    Next i
3422     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3428     If candidate Is Nothing Then
3429         Set made = NewestFeature()
    Else
3431         Set made = candidate
    End If
3433     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3435     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3437     shown = made.Name
3438     For Each piece In Split(LCase$(wanted), "|")
3439         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3441     If shown = beforeName Or Not found Then
3442         stepLabel = currentIdentity & ": " & apiName
3443         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3445     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3450     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3452     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3456     If returned Then Exit Sub
3457     RecordMitigation "variable-helix-call-returned-false", False, True
3458     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3466     Set helixData = helix.GetDefinition()
3467     If helixData Is Nothing Then
3468         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3469         Exit Sub
    End If
3471     pitchCount = "n/a"
3472     If wantVariable Then
3473         pitchCount = "unreadable"
3474         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3476         pitchCount = CStr(helixData.PitchCount)
3477         If Err.Number <> 0 Then pitchCount = "unreadable"
3478         Err.Clear
3479         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3482     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3484     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3489     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3490     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3492         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3494     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3496         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3498     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3500         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3502     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3503     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3510     doc.ClearSelection2 True
3511     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3512     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3514     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3515     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3516     HelixReadBack made, expected, label, False
3517     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 10 candidates: HeightAndPitch with each region's
    ' cumulative height (the mean pitch of a region times its revolutions), or PitchAndRevolution with its revolutions; the sketch
    ' selected by Select2 or by name.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long, byHeight As Boolean
    Dim total As Double, argument As Double
3526     chosen = probeCandidate
3527     If Not IsVariableCandidate(chosen) Then chosen = "height-pitch-cumulative-height"
3528     byHeight = (Left$(chosen, 12) = "height-pitch")
3529     If byHeight Then defined = swHelixDefinedBy_HeightAndPitch Else defined = swHelixDefinedBy_PitchAndRevolution
    stepLabel = currentIdentity & ": ClearSelection2"
3531     doc.ClearSelection2 True
3532     If Right$(chosen, 14) = "sketch-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3534         doc.Extension.SelectByID2 sketchFeature.Name, "SKETCH", 0#, 0#, 0#, False, 0, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3536         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , "The helix sketch " & sketchFeature.Name & " could not be selected by name" & SelectionSummary()
    Else
3538         SelectFeature sketchFeature, False, 0, "Helix sketch", ""
    End If
3540     beforeName = NewestName()
3541     If IsVariableCandidate(probeCandidate) Then probeNote = chosen & ": Helixdef " & CStr(defined) & ", region argument " & IIf(byHeight, "cumulative height", "revolutions")
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3543     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3545     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3546     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3547         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3548         If byHeight Then argument = total Else argument = regions(3 * i)
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3550         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(argument, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3553     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3554     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3555     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3556     Set BuildVariableHelix = made
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3561     IsVariableCandidate = (itemName = "height-pitch-cumulative-height" Or itemName = "revolution-pitch-revolutions" Or itemName = "height-pitch-sketch-by-name" Or itemName = "revolution-pitch-sketch-by-name")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3570     Set reference = curveFeature.GetSpecificFeature2()
3571     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3573     Set firstEdge = reference.GetFirstSegment()
3574     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3576     Set curveObject = firstEdge.GetCurve()
3577     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3579     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3581     values = curveObject.Evaluate2(startParameter, 1)
3582     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3583     first = LBound(values)
3584     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3585     For i = 0 To 2
3586         helixStart(i) = CDbl(values(first + i))
3587         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3589     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3590     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3591     For i = 0 To 2
3592         helixTangent(i) = helixTangent(i) / length
    Next i
3594     helixStartKnown = True
End Sub

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3601     doc.SketchManager.Insert3DSketch True
3602     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
3603     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
3605     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
3606     EndEntity
3607     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3609     doc.SketchManager.Insert3DSketch True
3610     Set sketchFeature = NewestFeature()
3611     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3613     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3615     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3617     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
3619     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
3627     CurveStart curveFeature
3628     note = ""
3629     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
3630     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
3632     chosen = probeCandidate
3633     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
3635     doc.ClearSelection2 True
3636     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3637     first = swRefPlaneReferenceConstraint_Perpendicular
3638     second = swRefPlaneReferenceConstraint_Coincident
3639     If chosen = "origin-on-curve" Then
3640         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
3641         second = 0
3642         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
3644         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
3646         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
3648     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
3649     If chosen = probeCandidate Then probeNote = chosen & ": " & how
3650     summary = SelectionSummary()
3651     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3653     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
3654     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3655     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
3660     If helixStartKnown Then
3661         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
3663         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double
3671     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
3673     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
3674     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
3675     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
3676     first = LBound(matrix)
3677     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
3678     If dotValue > 1# Then dotValue = 1#
3679     If dotValue < 0.000000000001 Then
3680         angle = 1.5707963267949
    Else
3682         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
3684     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
3686     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
3687     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3693     doc.ClearSelection2 True
3694     sketchPlane = "on_plane"
3695     Require planeFeature, "Profile plane was not built"
3696     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3698     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3700     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3705     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3706     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3707     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3714     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3716     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3718     Set centrePoint = circleSegment.GetCenterPoint2()
3719     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3721     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3723     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3725     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3727     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3729     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3730     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3732     doc.SketchAddConstraints "sgATPIERCE"
3733     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3734     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3736     doc.ClearSelection2 True
3737     Exit Sub
Skipped:
3739     reason = Err.Description
3740     On Error Resume Next
3741     RecordMitigation "pierce-relation-skipped", True, True
3742     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3743     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3745     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3749     Select Case index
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
3861     Select Case index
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
3973     Select Case index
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
3985     Select Case index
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
4097     checkFailures = ""
4098     checkReport = ""
4099     Select Case index
        Case 0
4101             ExpectVolume 6000.0#
4102             ExpectBound 0, -1, -10.0#
4103             ExpectBound 1, -1, -15.0#
4104             ExpectBound 2, -1, 0.0#
4105             ExpectBound 0, 1, 10.0#
4106             ExpectBound 1, 1, 15.0#
4107             ExpectBound 2, 1, 10.0#
        Case 1
4109             ExpectVolume 7200.0#
4110             ExpectBound 0, -1, -10.0#
4111             ExpectBound 1, -1, -15.0#
4112             ExpectBound 2, -1, 0.0#
4113             ExpectBound 0, 1, 10.0#
4114             ExpectBound 1, 1, 15.0#
4115             ExpectBound 2, 1, 12.0#
        Case 2
4117             ExpectVolume 62831.85#
4118             ExpectBound 0, -1, -30.0#
4119             ExpectBound 1, -1, -30.0#
4120             ExpectBound 2, -1, 0.0#
4121             ExpectBound 0, 1, 30.0#
4122             ExpectBound 1, 1, 30.0#
4123             ExpectBound 2, 1, 40.0#
        Case 3
4125             ExpectVolume 47123.89#
4126             ExpectBound 2, -1, 0.0#
4127             ExpectBound 2, 1, 40.0#
        Case 4
4129             ExpectVolume 5803.65#
4130             ExpectBound 0, -1, -10.0#
4131             ExpectBound 1, -1, -15.0#
4132             ExpectBound 2, -1, 0.0#
4133             ExpectBound 0, 1, 10.0#
4134             ExpectBound 1, 1, 15.0#
4135             ExpectBound 2, 1, 10.0#
        Case 5
4137             ExpectVolume 5671.7#
4138             ExpectBound 0, -1, -10.0#
4139             ExpectBound 1, -1, -15.0#
4140             ExpectBound 2, -1, 0.0#
4141             ExpectBound 0, 1, 10.0#
4142             ExpectBound 1, 1, 15.0#
4143             ExpectBound 2, 1, 10.0#
        Case 6
4145             ExpectVolume 5991.42#
4146             ExpectBound 0, -1, -10.0#
4147             ExpectBound 1, -1, -15.0#
4148             ExpectBound 2, -1, 0.0#
4149             ExpectBound 0, 1, 10.0#
4150             ExpectBound 1, 1, 15.0#
4151             ExpectBound 2, 1, 10.0#
        Case 7
4153             ExpectVolume 5980.69#
4154             ExpectBound 0, -1, -10.0#
4155             ExpectBound 1, -1, -15.0#
4156             ExpectBound 2, -1, 0.0#
4157             ExpectBound 0, 1, 10.0#
4158             ExpectBound 1, 1, 15.0#
4159             ExpectBound 2, 1, 10.0#
        Case 8
4161             ExpectVolume 5982.83#
4162             ExpectBound 0, -1, -10.0#
4163             ExpectBound 1, -1, -15.0#
4164             ExpectBound 2, -1, 0.0#
4165             ExpectBound 0, 1, 10.0#
4166             ExpectBound 1, 1, 15.0#
4167             ExpectBound 2, 1, 10.0#
        Case 9
4169             ExpectBound 0, -1, -10.0#
4170             ExpectBound 1, -1, -15.0#
4171             ExpectBound 2, -1, 0.0#
4172             ExpectBound 0, 1, 10.0#
4173             ExpectBound 1, 1, 15.0#
4174             ExpectBound 2, 1, 10.0#
        Case 10
4176             ExpectBound 0, -1, -10.0#
4177             ExpectBound 1, -1, -15.0#
4178             ExpectBound 2, -1, 0.0#
4179             ExpectBound 0, 1, 10.0#
4180             ExpectBound 1, 1, 15.0#
4181             ExpectBound 2, 1, 10.0#
        Case 11
4183             ExpectVolume 5990.0#
4184             ExpectBound 0, -1, -10.0#
4185             ExpectBound 1, -1, -15.0#
4186             ExpectBound 2, -1, 0.0#
4187             ExpectBound 0, 1, 10.0#
4188             ExpectBound 1, 1, 15.0#
4189             ExpectBound 2, 1, 10.0#
        Case 12
4191             ExpectVolume 5977.5#
4192             ExpectBound 0, -1, -10.0#
4193             ExpectBound 1, -1, -15.0#
4194             ExpectBound 2, -1, 0.0#
4195             ExpectBound 0, 1, 10.0#
4196             ExpectBound 1, 1, 15.0#
4197             ExpectBound 2, 1, 10.0#
        Case 13
4199             ExpectVolume 5980.0#
4200             ExpectBound 0, -1, -10.0#
4201             ExpectBound 1, -1, -15.0#
4202             ExpectBound 2, -1, 0.0#
4203             ExpectBound 0, 1, 10.0#
4204             ExpectBound 1, 1, 15.0#
4205             ExpectBound 2, 1, 10.0#
        Case 14
4207             ExpectVolume 5980.0#
4208             ExpectBound 0, -1, -10.0#
4209             ExpectBound 1, -1, -15.0#
4210             ExpectBound 2, -1, 0.0#
4211             ExpectBound 0, 1, 10.0#
4212             ExpectBound 1, 1, 15.0#
4213             ExpectBound 2, 1, 10.0#
        Case 15
4215             ExpectVolume 5976.91#
4216             ExpectBound 0, -1, -10.0#
4217             ExpectBound 1, -1, -15.0#
4218             ExpectBound 2, -1, 0.0#
4219             ExpectBound 0, 1, 10.0#
4220             ExpectBound 1, 1, 15.0#
4221             ExpectBound 2, 1, 10.0#
        Case 16
4223             ExpectVolume 5976.91#
4224             ExpectBound 0, -1, -10.0#
4225             ExpectBound 1, -1, -15.0#
4226             ExpectBound 2, -1, 0.0#
4227             ExpectBound 0, 1, 10.0#
4228             ExpectBound 1, 1, 15.0#
4229             ExpectBound 2, 1, 10.0#
        Case 17
4231             ExpectVolume 2098.5#
4232             ExpectBound 0, -1, -10.0#
4233             ExpectBound 1, -1, -15.0#
4234             ExpectBound 2, -1, 0.0#
4235             ExpectBound 0, 1, 10.0#
4236             ExpectBound 1, 1, 15.0#
4237             ExpectBound 2, 1, 10.0#
        Case 18
4239             ExpectVolume 2672.0#
4240             ExpectBound 0, -1, -10.0#
4241             ExpectBound 1, -1, -15.0#
4242             ExpectBound 2, -1, 0.0#
4243             ExpectBound 0, 1, 10.0#
4244             ExpectBound 1, 1, 15.0#
4245             ExpectBound 2, 1, 10.0#
        Case 19
4247             ExpectVolume 11623.01#
4248             ExpectBound 0, -1, 0.0#
4249             ExpectBound 1, -1, 0.0#
4250             ExpectBound 2, -1, 0.0#
4251             ExpectBound 0, 1, 60.0#
4252             ExpectBound 1, 1, 40.0#
4253             ExpectBound 2, 1, 5.0#
        Case 20
4255             ExpectVolume 11497.35#
4256             ExpectBound 0, -1, 0.0#
4257             ExpectBound 1, -1, 0.0#
4258             ExpectBound 2, -1, 0.0#
4259             ExpectBound 0, 1, 60.0#
4260             ExpectBound 1, 1, 40.0#
4261             ExpectBound 2, 1, 5.0#
        Case 21
4263             ExpectVolume 13288.94#
4264             ExpectBound 0, -1, -30.0#
4265             ExpectBound 1, -1, -30.0#
4266             ExpectBound 2, -1, 0.0#
4267             ExpectBound 0, 1, 30.0#
4268             ExpectBound 1, 1, 30.0#
4269             ExpectBound 2, 1, 5.0#
        Case 22
4271             ExpectVolume 13006.19#
4272             ExpectBound 0, -1, -30.0#
4273             ExpectBound 1, -1, -30.0#
4274             ExpectBound 2, -1, 0.0#
4275             ExpectBound 0, 1, 30.0#
4276             ExpectBound 1, 1, 30.0#
4277             ExpectBound 2, 1, 5.0#
        Case 23
4279             ExpectVolume 6250.0#
4280             ExpectBound 0, -1, -10.0#
4281             ExpectBound 1, -1, -20.0#
4282             ExpectBound 2, -1, 0.0#
4283             ExpectBound 0, 1, 10.0#
4284             ExpectBound 1, 1, 20.0#
4285             ExpectBound 2, 1, 10.0#
        Case 24
4287             ExpectVolume 6300.0#
4288             ExpectBound 0, -1, -10.0#
4289             ExpectBound 1, -1, -20.0#
4290             ExpectBound 2, -1, 0.0#
4291             ExpectBound 0, 1, 10.0#
4292             ExpectBound 1, 1, 20.0#
4293             ExpectBound 2, 1, 10.0#
        Case 25
4295             ExpectVolume 825.71#
        Case 26
4297             ExpectVolume 1290.17#
        Case 27
4299             ExpectBound 0, -1, -10.0#
4300             ExpectBound 1, -1, -10.0#
4301             ExpectBound 2, -1, 0.0#
4302             ExpectBound 0, 1, 10.0#
4303             ExpectBound 1, 1, 10.0#
4304             ExpectBound 2, 1, 30.0#
        Case 28
4306             ExpectBound 0, -1, -10.0#
4307             ExpectBound 1, -1, -10.0#
4308             ExpectBound 2, -1, 0.0#
4309             ExpectBound 0, 1, 10.0#
4310             ExpectBound 1, 1, 10.0#
4311             ExpectBound 2, 1, 40.0#
        Case 29
4313             ExpectVolume 6000.0#
4314             ExpectSize 0, 20.0#
4315             ExpectSize 1, 30.0#
4316             ExpectSize 2, 10.0#
        Case 30
4318             ExpectVolume 9375.0#
4319             ExpectSize 0, 25.0#
4320             ExpectSize 1, 30.0#
4321             ExpectSize 2, 12.5#
        Case 31
4323             ExpectVolume 392.7#
4324             ExpectBound 0, -1, -5.0#
4325             ExpectBound 1, -1, -5.0#
4326             ExpectBound 2, -1, 15.0#
4327             ExpectBound 0, 1, 5.0#
4328             ExpectBound 1, 1, 5.0#
4329             ExpectBound 2, 1, 20.0#
        Case 32
4331             ExpectVolume 392.7#
4332             ExpectBound 0, -1, -5.0#
4333             ExpectBound 1, -1, -5.0#
4334             ExpectBound 2, -1, 20.0#
4335             ExpectBound 0, 1, 5.0#
4336             ExpectBound 1, 1, 5.0#
4337             ExpectBound 2, 1, 25.0#
        Case 33
4339             ExpectVolume 299.43#
        Case 34
4341             ExpectVolume 318.09#
        Case 35
4343             ExpectVolume 6000.0#
4344             ExpectBound 0, -1, -10.0#
4345             ExpectBound 1, -1, -15.0#
4346             ExpectBound 2, -1, 0.0#
4347             ExpectBound 0, 1, 10.0#
4348             ExpectBound 1, 1, 15.0#
4349             ExpectBound 2, 1, 10.0#
        Case 36
4351             ExpectVolume 6000.0#
4352             ExpectBound 0, -1, -10.0#
4353             ExpectBound 1, -1, -15.0#
4354             ExpectBound 2, -1, 0.0#
4355             ExpectBound 0, 1, 10.0#
4356             ExpectBound 1, 1, 15.0#
4357             ExpectBound 2, 1, 10.0#
        Case 37
4359             ExpectVolume 392.7#
4360             ExpectSize 0, 5.0#
4361             ExpectSize 1, 5.0#
4362             ExpectSize 2, 20.0#
        Case 38
4364             ExpectVolume 12000.0#
4365             ExpectBound 0, -1, 0.0#
4366             ExpectBound 1, -1, 0.0#
4367             ExpectBound 2, -1, 0.0#
4368             ExpectBound 0, 1, 100.0#
4369             ExpectBound 1, 1, 60.0#
4370             ExpectBound 2, 1, 2.0#
4371             ExpectSheet "bend_radius", 1.0#
4372             ExpectSheet "k_factor", 0.44#
4373             ExpectSheet "thickness", 2.0#
        Case 39
4375             ExpectVolume 15000.0#
4376             ExpectBound 0, -1, 0.0#
4377             ExpectBound 1, -1, 0.0#
4378             ExpectBound 2, -1, 0.0#
4379             ExpectBound 0, 1, 100.0#
4380             ExpectBound 1, 1, 60.0#
4381             ExpectBound 2, 1, 2.5#
4382             ExpectSheet "bend_radius", 1.0#
4383             ExpectSheet "k_factor", 0.44#
4384             ExpectSheet "thickness", 2.5#
        Case 40
4386             ExpectVolume 15428.32#
4387             ExpectBound 0, -1, 0.0#
4388             ExpectBound 1, -1, 0.0#
4389             ExpectBound 2, -1, 0.0#
4390             ExpectBound 0, 1, 100.0#
4391             ExpectBound 2, 1, 20.0#
4392             ExpectSheet "bend_radius", 1.0#
4393             ExpectSheet "k_factor", 0.44#
4394             ExpectSheet "thickness", 2.0#
        Case 41
4396             ExpectVolume 16428.32#
4397             ExpectBound 0, -1, 0.0#
4398             ExpectBound 1, -1, 0.0#
4399             ExpectBound 2, -1, 0.0#
4400             ExpectBound 0, 1, 100.0#
4401             ExpectBound 2, 1, 25.0#
4402             ExpectSheet "bend_radius", 1.0#
4403             ExpectSheet "k_factor", 0.44#
4404             ExpectSheet "thickness", 2.0#
        Case 42
4406             ExpectSheet "bend_radius", 1.0#
4407             ExpectSheet "k_factor", 0.44#
4408             ExpectSheet "thickness", 2.0#
        Case 43
4410             ExpectSheet "bend_radius", 1.0#
4411             ExpectSheet "k_factor", 0.44#
4412             ExpectSheet "thickness", 2.0#
        Case 44
4414             ExpectSheet "bend_radius", 1.0#
4415             ExpectSheet "k_factor", 0.44#
4416             ExpectSheet "thickness", 2.0#
        Case 45
4418             ExpectBound 0, -1, 0.0#
4419             ExpectBound 1, -1, 0.0#
4420             ExpectBound 2, -1, 0.0#
4421             ExpectBound 0, 1, 100.0#
4422             ExpectBound 2, 1, 20.0#
4423             ExpectSheet "bend_radius", 1.0#
4424             ExpectSheet "k_factor", 0.44#
4425             ExpectSheet "thickness", 2.0#
        Case 46
4427             ExpectBound 0, -1, 0.0#
4428             ExpectBound 1, -1, 0.0#
4429             ExpectBound 2, -1, 0.0#
4430             ExpectBound 0, 1, 100.0#
4431             ExpectBound 2, 1, 20.0#
4432             ExpectSheet "bend_radius", 1.0#
4433             ExpectSheet "k_factor", 0.44#
4434             ExpectSheet "thickness", 2.0#
        Case 47
4436             ExpectVolume 15428.32#
4437             ExpectBound 0, -1, 0.0#
4438             ExpectBound 1, -1, 0.0#
4439             ExpectBound 2, -1, 0.0#
4440             ExpectBound 0, 1, 100.0#
4441             ExpectBound 2, 1, 20.0#
4442             ExpectSheet "bend_radius", 1.0#
4443             ExpectSheet "k_factor", 0.44#
4444             ExpectSheet "thickness", 2.0#
        Case 49
4446             ExpectBound 0, -1, 0.0#
4447             ExpectBound 1, -1, 0.0#
4448             ExpectBound 2, -1, 0.0#
4449             ExpectBound 2, 1, 20.0#
4450             ExpectSheet "bend_radius", 1.0#
4451             ExpectSheet "k_factor", 0.44#
4452             ExpectSheet "thickness", 2.0#
        Case 50
4454             ExpectBound 0, -1, 0.0#
4455             ExpectBound 1, -1, 0.0#
4456             ExpectBound 2, -1, 0.0#
4457             ExpectBound 2, 1, 20.0#
4458             ExpectSheet "bend_radius", 1.0#
4459             ExpectSheet "k_factor", 0.44#
4460             ExpectSheet "thickness", 2.0#
        Case 51
4462             ExpectBound 0, -1, 0.0#
4463             ExpectBound 1, -1, 0.0#
4464             ExpectBound 2, -1, 0.0#
4465             ExpectBound 2, 1, 20.0#
4466             ExpectSheet "bend_radius", 1.0#
4467             ExpectSheet "k_factor", 0.44#
4468             ExpectSheet "thickness", 2.0#
        Case 52
4470             ExpectBound 0, -1, 0.0#
4471             ExpectBound 1, -1, 0.0#
4472             ExpectBound 2, -1, 0.0#
4473             ExpectBound 2, 1, 20.0#
4474             ExpectSheet "bend_radius", 1.0#
4475             ExpectSheet "k_factor", 0.44#
4476             ExpectSheet "thickness", 2.0#
        Case 53
4478             ExpectBound 0, -1, 0.0#
4479             ExpectBound 1, -1, 0.0#
4480             ExpectBound 2, -1, 0.0#
4481             ExpectBound 2, 1, 20.0#
4482             ExpectSheet "bend_radius", 1.0#
4483             ExpectSheet "k_factor", 0.44#
4484             ExpectSheet "thickness", 2.0#
        Case 54
4486             ExpectBound 0, -1, 0.0#
4487             ExpectBound 1, -1, 0.0#
4488             ExpectBound 2, -1, 0.0#
4489             ExpectBound 2, 1, 20.0#
4490             ExpectSheet "bend_radius", 1.0#
4491             ExpectSheet "k_factor", 0.44#
4492             ExpectSheet "thickness", 2.0#
        Case 55
4494             ExpectVolume 16970.8#
4495             ExpectSheet "bend_radius", 1.0#
4496             ExpectSheet "k_factor", 0.44#
4497             ExpectSheet "thickness", 2.0#
        Case 56
4499             ExpectVolume 17027.88#
4500             ExpectSheet "bend_radius", 1.0#
4501             ExpectSheet "k_factor", 0.44#
4502             ExpectSheet "thickness", 2.0#
        Case 60
4504             ExpectVolume 16970.8#
4505             ExpectSheet "bend_radius", 1.0#
4506             ExpectSheet "k_factor", 0.44#
4507             ExpectSheet "thickness", 2.0#
        Case 61
4509             ExpectSheet "bend_radius", 1.0#
4510             ExpectSheet "k_factor", 0.44#
4511             ExpectSheet "thickness", 2.0#
        Case 62
4513             ExpectBound 0, -1, 0.0#
4514             ExpectBound 1, -1, 0.0#
4515             ExpectBound 2, -1, 0.0#
4516             ExpectBound 2, 1, 20.0#
4517             ExpectSheet "bend_radius", 1.0#
4518             ExpectSheet "k_factor", 0.44#
4519             ExpectSheet "thickness", 2.0#
        Case 63
4521             ExpectVolume 15428.32#
4522             ExpectSheet "bend_radius", 1.0#
4523             ExpectSheet "k_factor", 0.44#
4524             ExpectSheet "thickness", 2.0#
        Case 64
4526             ExpectVolume 15428.32#
4527             ExpectSheet "bend_radius", 1.0#
4528             ExpectSheet "k_factor", 0.44#
4529             ExpectSheet "thickness", 2.0#
        Case 65
4531             ExpectVolume 15428.32#
4532             ExpectSheet "bend_radius", 1.0#
4533             ExpectSheet "k_factor", 0.44#
4534             ExpectSheet "thickness", 2.0#
        Case 66
4536             ExpectVolume 15428.32#
4537             ExpectSheet "bend_radius", 1.0#
4538             ExpectSheet "k_factor", 0.44#
4539             ExpectSheet "thickness", 2.0#
        Case 67
4541             ExpectVolume 11996.14#
4542             ExpectBound 0, -1, 0.0#
4543             ExpectBound 1, -1, 0.0#
4544             ExpectBound 2, -1, 0.0#
4545             ExpectBound 0, 1, 100.0#
4546             ExpectBound 1, 1, 60.0#
4547             ExpectBound 2, 1, 2.0#
4548             ExpectSheet "bend_radius", 1.0#
4549             ExpectSheet "k_factor", 0.44#
4550             ExpectSheet "thickness", 2.0#
        Case 68
4552             ExpectVolume 11989.27#
4553             ExpectBound 0, -1, 0.0#
4554             ExpectBound 1, -1, 0.0#
4555             ExpectBound 2, -1, 0.0#
4556             ExpectBound 0, 1, 100.0#
4557             ExpectBound 1, 1, 60.0#
4558             ExpectBound 2, 1, 2.0#
4559             ExpectSheet "bend_radius", 1.0#
4560             ExpectSheet "k_factor", 0.44#
4561             ExpectSheet "thickness", 2.0#
        Case 69
4563             ExpectVolume 11984.55#
4564             ExpectBound 0, -1, 0.0#
4565             ExpectBound 1, -1, 0.0#
4566             ExpectBound 2, -1, 0.0#
4567             ExpectBound 0, 1, 100.0#
4568             ExpectBound 1, 1, 60.0#
4569             ExpectBound 2, 1, 2.0#
4570             ExpectSheet "bend_radius", 1.0#
4571             ExpectSheet "k_factor", 0.44#
4572             ExpectSheet "thickness", 2.0#
        Case 70
4574             ExpectVolume 11943.45#
4575             ExpectBound 0, -1, 0.0#
4576             ExpectBound 1, -1, 0.0#
4577             ExpectBound 2, -1, 0.0#
4578             ExpectBound 0, 1, 100.0#
4579             ExpectBound 1, 1, 60.0#
4580             ExpectBound 2, 1, 2.0#
4581             ExpectSheet "bend_radius", 1.0#
4582             ExpectSheet "k_factor", 0.44#
4583             ExpectSheet "thickness", 2.0#
        Case 71
4585             ExpectVolume 11830.35#
4586             ExpectBound 0, -1, 0.0#
4587             ExpectBound 1, -1, 0.0#
4588             ExpectBound 2, -1, 0.0#
4589             ExpectBound 0, 1, 100.0#
4590             ExpectBound 1, 1, 60.0#
4591             ExpectBound 2, 1, 2.0#
4592             ExpectSheet "bend_radius", 1.0#
4593             ExpectSheet "k_factor", 0.44#
4594             ExpectSheet "thickness", 2.0#
        Case 72
4596             ExpectVolume 11660.71#
4597             ExpectBound 0, -1, 0.0#
4598             ExpectBound 1, -1, 0.0#
4599             ExpectBound 2, -1, 0.0#
4600             ExpectBound 0, 1, 100.0#
4601             ExpectBound 1, 1, 60.0#
4602             ExpectBound 2, 1, 2.0#
4603             ExpectSheet "bend_radius", 1.0#
4604             ExpectSheet "k_factor", 0.44#
4605             ExpectSheet "thickness", 2.0#
        Case 73
4607             ExpectVolume 11660.71#
4608             ExpectBound 0, -1, 0.0#
4609             ExpectBound 1, -1, 0.0#
4610             ExpectBound 2, -1, 0.0#
4611             ExpectBound 0, 1, 100.0#
4612             ExpectBound 1, 1, 60.0#
4613             ExpectBound 2, 1, 2.0#
4614             ExpectSheet "bend_radius", 1.0#
4615             ExpectSheet "k_factor", 0.44#
4616             ExpectSheet "thickness", 2.0#
        Case 97
4618             ExpectVolume 792.06#
4619             ExpectBound 0, -1, -11.0#
4620             ExpectBound 1, -1, -0.997#
4621             ExpectBound 2, -1, -11.0#
4622             ExpectBound 0, 1, 11.0#
4623             ExpectBound 1, 1, 20.997#
4624             ExpectBound 2, 1, 11.0#
        Case 98
4626             ExpectVolume 792.06#
4627             ExpectBound 0, -1, -11.0#
4628             ExpectBound 1, -1, -20.997#
4629             ExpectBound 2, -1, -11.0#
4630             ExpectBound 0, 1, 11.0#
4631             ExpectBound 1, 1, 0.997#
4632             ExpectBound 2, 1, 11.0#
        Case 99
4634             ExpectVolume 792.06#
4635             ExpectBound 0, -1, -11.0#
4636             ExpectBound 1, -1, -0.997#
4637             ExpectBound 2, -1, -11.0#
4638             ExpectBound 0, 1, 11.0#
4639             ExpectBound 1, 1, 20.997#
4640             ExpectBound 2, 1, 11.0#
        Case 100
4642             ExpectVolume 792.06#
4643             ExpectBound 0, -1, -11.0#
4644             ExpectBound 1, -1, -0.997#
4645             ExpectBound 2, -1, -11.0#
4646             ExpectBound 0, 1, 11.0#
4647             ExpectBound 1, 1, 20.997#
4648             ExpectBound 2, 1, 11.0#
        Case 101
4650             ExpectVolume 792.06#
4651             ExpectBound 0, -1, -11.0#
4652             ExpectBound 1, -1, -0.997#
4653             ExpectBound 2, -1, -11.0#
4654             ExpectBound 0, 1, 11.0#
4655             ExpectBound 1, 1, 20.997#
4656             ExpectBound 2, 1, 11.0#
        Case 102
4658             ExpectVolume 1580.51#
4659             ExpectBound 1, -1, -1.0#
4660             ExpectBound 1, 1, 1.0#
4661             ExpectSize 0, 59.512#
4662             ExpectSize 1, 2.0#
4663             ExpectSize 2, 57.023#
        Case 103
4665             ExpectBound 1, -1, -0.997#
4666             ExpectBound 1, 1, 20.998#
4667             ExpectSize 0, 28.612#
4668             ExpectSize 1, 21.995#
4669             ExpectSize 2, 28.173#
        Case 104
4671             ExpectBound 0, -1, -11.0#
4672             ExpectBound 1, -1, -0.997#
4673             ExpectBound 2, -1, -11.0#
4674             ExpectBound 0, 1, 11.0#
4675             ExpectBound 2, 1, 11.0#
        Case 105
4677             ExpectVolume 9608.63#
4678             ExpectBound 0, -1, 0.0#
4679             ExpectBound 1, -1, 0.0#
4680             ExpectBound 2, -1, 0.0#
4681             ExpectBound 0, 1, 40.0#
4682             ExpectBound 1, 1, 30.0#
4683             ExpectBound 2, 1, 30.0#
    End Select
4685     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
4689     Select Case index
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
4714     Select Case index
        Case 49
4716             If number = 1 Then CandidateName = "length-less-thickness"
4717             If number = 2 Then CandidateName = "profile-less-thickness"
4718             If number = 3 Then CandidateName = "offset-less-thickness"
4719             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
4721             If number = 1 Then CandidateName = "length-less-thickness"
4722             If number = 2 Then CandidateName = "profile-less-thickness"
4723             If number = 3 Then CandidateName = "offset-less-thickness"
4724             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
4726             If number = 1 Then CandidateName = "length-less-thickness"
4727             If number = 2 Then CandidateName = "profile-less-thickness"
4728             If number = 3 Then CandidateName = "offset-less-thickness"
4729             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
4731             If number = 1 Then CandidateName = "length-less-thickness"
4732             If number = 2 Then CandidateName = "profile-less-thickness"
4733             If number = 3 Then CandidateName = "offset-less-thickness"
4734             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
4736             If number = 1 Then CandidateName = "length-less-thickness"
4737             If number = 2 Then CandidateName = "profile-less-thickness"
4738             If number = 3 Then CandidateName = "offset-less-thickness"
4739             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
4741             If number = 1 Then CandidateName = "length-less-thickness"
4742             If number = 2 Then CandidateName = "profile-less-thickness"
4743             If number = 3 Then CandidateName = "offset-less-thickness"
4744             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
4746             If number = 1 Then CandidateName = "reverse-false"
4747             If number = 2 Then CandidateName = "reverse-true"
4748             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4749             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
4751             If number = 1 Then CandidateName = "reverse-false"
4752             If number = 2 Then CandidateName = "reverse-true"
4753             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4754             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
4756             If number = 1 Then CandidateName = "reverse-false"
4757             If number = 2 Then CandidateName = "reverse-true"
4758             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4759             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
4761             If number = 1 Then CandidateName = "reverse-false"
4762             If number = 2 Then CandidateName = "reverse-true"
4763             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4764             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
4766             If number = 1 Then CandidateName = "length-less-thickness"
4767             If number = 2 Then CandidateName = "profile-less-thickness"
4768             If number = 3 Then CandidateName = "offset-less-thickness"
4769             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
4771             If number = 1 Then CandidateName = "edge-distance-align1"
4772             If number = 2 Then CandidateName = "edge-distance-align2"
4773             If number = 3 Then CandidateName = "face-distance-align1"
4774             If number = 4 Then CandidateName = "face-distance-align2"
4775             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
4777             If number = 1 Then CandidateName = "curve-start-vertex"
4778             If number = 2 Then CandidateName = "origin-on-curve"
4779             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 98
4781             If number = 1 Then CandidateName = "curve-start-vertex"
4782             If number = 2 Then CandidateName = "origin-on-curve"
4783             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 99
4785             If number = 1 Then CandidateName = "curve-start-vertex"
4786             If number = 2 Then CandidateName = "origin-on-curve"
4787             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 100
4789             If number = 1 Then CandidateName = "curve-start-vertex"
4790             If number = 2 Then CandidateName = "origin-on-curve"
4791             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 101
4793             If number = 1 Then CandidateName = "curve-start-vertex"
4794             If number = 2 Then CandidateName = "origin-on-curve"
4795             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 102
4797             If number = 1 Then CandidateName = "curve-start-vertex"
4798             If number = 2 Then CandidateName = "origin-on-curve"
4799             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 103
4801             If number = 1 Then CandidateName = "curve-start-vertex"
4802             If number = 2 Then CandidateName = "origin-on-curve"
4803             If number = 3 Then CandidateName = "3d-sketch-point"
        Case 104
4805             If number = 1 Then CandidateName = "height-pitch-cumulative-height"
4806             If number = 2 Then CandidateName = "revolution-pitch-revolutions"
4807             If number = 3 Then CandidateName = "height-pitch-sketch-by-name"
4808             If number = 4 Then CandidateName = "revolution-pitch-sketch-by-name"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
4813     Select Case index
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
4925     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4929     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4935     Select Case index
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
5011             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5012             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5014             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5015             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5017             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5018             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5020             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5021             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5023             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5024             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5026             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5027             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5029             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5030             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5032             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5033             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5035             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5036             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5038             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5039             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5041             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5042             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5044             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5045             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5047             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5048             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5050             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5051             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5053             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5054             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5056             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5057             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5059             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5060             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5062             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5063             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5065             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5066             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5068             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5069             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5071             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5072             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5074             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5075             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5077             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5078             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5089             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5094     Select Case index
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
5127     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5130     doc.ClearSelection2 True
5131     StartSketch "XY", Nothing, 0.0#
5132     p = LocalPoint(0.0#, 0.0#, 0.0#)
5133     q = p
5134     p(0) = p(0) - 0.01#
5135     p(1) = p(1) - 0.015#
5136     q(0) = q(0) + 0.01#
5137     q(1) = q(1) + 0.015#
5138     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5139     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5141     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5142     EndEntity
5143     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5144     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5145     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5147     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5149     doc.SketchManager.InsertSketch True
5150     Set feature = NewestFeature()
5151     Remember "0", feature
5152     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5153     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5155     doc.ClearSelection2 True
5156     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5158     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5160     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5161     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5169     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5172     doc.ClearSelection2 True
5173     StartSketch "XY", Nothing, 0.0#
5174     p = LocalPoint(0.0#, 0.0#, 0.0#)
5175     q = p
5176     p(0) = p(0) - 0.01#
5177     p(1) = p(1) - 0.015#
5178     q(0) = q(0) + 0.01#
5179     q(1) = q(1) + 0.015#
5180     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5181     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5183     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5184     EndEntity
5185     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5186     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5187     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5189     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5191     doc.SketchManager.InsertSketch True
5192     Set feature = NewestFeature()
5193     Remember "0", feature
5194     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5195     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5197     doc.ClearSelection2 True
5198     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5200     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5202     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5203     Remember "1", feature
End Sub

Private Sub Build2()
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
5233     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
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
5246     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5247     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5256     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5259     doc.ClearSelection2 True
5260     StartSketch "XZ", Nothing, 0.0#
5261     p = LocalPoint(0.02#, 0.0#, 0.0#)
5262     q = LocalPoint(0.03#, 0.0#, 0.04#)
5263     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5264     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5266     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5267     EndEntity
5268     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5269     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5270     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5272     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5274     doc.SketchManager.InsertSketch True
5275     Set feature = NewestFeature()
5276     Remember "0", feature
5277     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5278     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5280     doc.ClearSelection2 True
5281     Set feature = Ref("last")
5282     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5284     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5286     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5288     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5290     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5291     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5300     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5303     doc.ClearSelection2 True
5304     StartSketch "XY", Nothing, 0.0#
5305     p = LocalPoint(0.0#, 0.0#, 0.0#)
5306     q = p
5307     p(0) = p(0) - 0.01#
5308     p(1) = p(1) - 0.015#
5309     q(0) = q(0) + 0.01#
5310     q(1) = q(1) + 0.015#
5311     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5312     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5314     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5315     EndEntity
5316     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5317     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5318     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5320     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5322     doc.SketchManager.InsertSketch True
5323     Set feature = NewestFeature()
5324     Remember "0", feature
5325     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5328     doc.ClearSelection2 True
5329     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5331     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5333     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5334     Remember "1", feature
5335     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5338     doc.ClearSelection2 True
5339     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5340     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5342     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5343     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5352     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5355     doc.ClearSelection2 True
5356     StartSketch "XY", Nothing, 0.0#
5357     p = LocalPoint(0.0#, 0.0#, 0.0#)
5358     q = p
5359     p(0) = p(0) - 0.01#
5360     p(1) = p(1) - 0.015#
5361     q(0) = q(0) + 0.01#
5362     q(1) = q(1) + 0.015#
5363     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5364     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5366     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5367     EndEntity
5368     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5369     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5370     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5372     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5374     doc.SketchManager.InsertSketch True
5375     Set feature = NewestFeature()
5376     Remember "0", feature
5377     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5378     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5380     doc.ClearSelection2 True
5381     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5383     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5385     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5386     Remember "1", feature
5387     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5388     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5390     doc.ClearSelection2 True
5391     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5392     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5394     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5395     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5403     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5404     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5406     doc.ClearSelection2 True
5407     StartSketch "XY", Nothing, 0.0#
5408     p = LocalPoint(0.0#, 0.0#, 0.0#)
5409     q = p
5410     p(0) = p(0) - 0.01#
5411     p(1) = p(1) - 0.015#
5412     q(0) = q(0) + 0.01#
5413     q(1) = q(1) + 0.015#
5414     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5415     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5417     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5418     EndEntity
5419     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5420     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5421     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5423     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5425     doc.SketchManager.InsertSketch True
5426     Set feature = NewestFeature()
5427     Remember "0", feature
5428     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5431     doc.ClearSelection2 True
5432     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5434     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5436     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5437     Remember "1", feature
5438     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5441     doc.ClearSelection2 True
5442     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5444     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5445     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5446     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5454     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5455     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5457     doc.ClearSelection2 True
5458     StartSketch "XY", Nothing, 0.0#
5459     p = LocalPoint(0.0#, 0.0#, 0.0#)
5460     q = p
5461     p(0) = p(0) - 0.01#
5462     p(1) = p(1) - 0.015#
5463     q(0) = q(0) + 0.01#
5464     q(1) = q(1) + 0.015#
5465     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5466     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5468     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5469     EndEntity
5470     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5471     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5472     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5474     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5476     doc.SketchManager.InsertSketch True
5477     Set feature = NewestFeature()
5478     Remember "0", feature
5479     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5482     doc.ClearSelection2 True
5483     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5485     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5487     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5488     Remember "1", feature
5489     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5490     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5492     doc.ClearSelection2 True
5493     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5495     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5496     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5497     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5505     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5508     doc.ClearSelection2 True
5509     StartSketch "XY", Nothing, 0.0#
5510     p = LocalPoint(0.0#, 0.0#, 0.0#)
5511     q = p
5512     p(0) = p(0) - 0.01#
5513     p(1) = p(1) - 0.015#
5514     q(0) = q(0) + 0.01#
5515     q(1) = q(1) + 0.015#
5516     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5517     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5519     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5520     EndEntity
5521     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5522     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5523     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5525     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5527     doc.SketchManager.InsertSketch True
5528     Set feature = NewestFeature()
5529     Remember "0", feature
5530     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5531     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5533     doc.ClearSelection2 True
5534     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5536     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5538     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5539     Remember "1", feature
5540     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5543     doc.ClearSelection2 True
5544     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5545     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5547     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5548     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5549     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5559     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5562     doc.ClearSelection2 True
5563     StartSketch "XY", Nothing, 0.0#
5564     p = LocalPoint(0.0#, 0.0#, 0.0#)
5565     q = p
5566     p(0) = p(0) - 0.01#
5567     p(1) = p(1) - 0.015#
5568     q(0) = q(0) + 0.01#
5569     q(1) = q(1) + 0.015#
5570     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5571     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5573     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5574     EndEntity
5575     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5576     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5577     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5579     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5581     doc.SketchManager.InsertSketch True
5582     Set feature = NewestFeature()
5583     Remember "0", feature
5584     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5587     doc.ClearSelection2 True
5588     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5590     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5592     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5593     Remember "1", feature
5594     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5595     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5597     doc.ClearSelection2 True
5598     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5599     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5600     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5601     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5603     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5604     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5605     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5606     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5607     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5617     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5620     doc.ClearSelection2 True
5621     StartSketch "XY", Nothing, 0.0#
5622     p = LocalPoint(0.0#, 0.0#, 0.0#)
5623     q = p
5624     p(0) = p(0) - 0.01#
5625     p(1) = p(1) - 0.015#
5626     q(0) = q(0) + 0.01#
5627     q(1) = q(1) + 0.015#
5628     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5629     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5631     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5632     EndEntity
5633     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5634     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5635     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5637     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5639     doc.SketchManager.InsertSketch True
5640     Set feature = NewestFeature()
5641     Remember "0", feature
5642     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5645     doc.ClearSelection2 True
5646     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5648     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5650     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5651     Remember "1", feature
5652     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5655     doc.ClearSelection2 True
5656     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5657     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5658     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5659     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5661     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5662     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5663     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5664     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5665     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5673     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5676     doc.ClearSelection2 True
5677     StartSketch "XY", Nothing, 0.0#
5678     p = LocalPoint(0.0#, 0.0#, 0.0#)
5679     q = p
5680     p(0) = p(0) - 0.01#
5681     p(1) = p(1) - 0.015#
5682     q(0) = q(0) + 0.01#
5683     q(1) = q(1) + 0.015#
5684     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5685     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5687     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5688     EndEntity
5689     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5690     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5691     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5693     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5695     doc.SketchManager.InsertSketch True
5696     Set feature = NewestFeature()
5697     Remember "0", feature
5698     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5701     doc.ClearSelection2 True
5702     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5704     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5706     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5707     Remember "1", feature
5708     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5711     doc.ClearSelection2 True
5712     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5714     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5715     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5716     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5724     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5727     doc.ClearSelection2 True
5728     StartSketch "XY", Nothing, 0.0#
5729     p = LocalPoint(0.0#, 0.0#, 0.0#)
5730     q = p
5731     p(0) = p(0) - 0.01#
5732     p(1) = p(1) - 0.015#
5733     q(0) = q(0) + 0.01#
5734     q(1) = q(1) + 0.015#
5735     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5736     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5738     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5739     EndEntity
5740     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5741     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5742     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5744     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5746     doc.SketchManager.InsertSketch True
5747     Set feature = NewestFeature()
5748     Remember "0", feature
5749     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5752     doc.ClearSelection2 True
5753     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5755     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5757     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5758     Remember "1", feature
5759     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5762     doc.ClearSelection2 True
5763     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5765     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5766     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5767     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5775     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5778     doc.ClearSelection2 True
5779     StartSketch "XY", Nothing, 0.0#
5780     p = LocalPoint(0.0#, 0.0#, 0.0#)
5781     q = p
5782     p(0) = p(0) - 0.01#
5783     p(1) = p(1) - 0.015#
5784     q(0) = q(0) + 0.01#
5785     q(1) = q(1) + 0.015#
5786     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5787     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5789     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5790     EndEntity
5791     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5792     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5793     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5795     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5797     doc.SketchManager.InsertSketch True
5798     Set feature = NewestFeature()
5799     Remember "0", feature
5800     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5803     doc.ClearSelection2 True
5804     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5806     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5808     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5809     Remember "1", feature
5810     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5811     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5813     doc.ClearSelection2 True
5814     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5815     If swMajor >= 34 Then
5816         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5818         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5821         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5823     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5824     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5832     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5835     doc.ClearSelection2 True
5836     StartSketch "XY", Nothing, 0.0#
5837     p = LocalPoint(0.0#, 0.0#, 0.0#)
5838     q = p
5839     p(0) = p(0) - 0.01#
5840     p(1) = p(1) - 0.015#
5841     q(0) = q(0) + 0.01#
5842     q(1) = q(1) + 0.015#
5843     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5844     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5846     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5847     EndEntity
5848     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5849     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5850     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5852     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5854     doc.SketchManager.InsertSketch True
5855     Set feature = NewestFeature()
5856     Remember "0", feature
5857     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5860     doc.ClearSelection2 True
5861     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5863     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5865     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5866     Remember "1", feature
5867     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5870     doc.ClearSelection2 True
5871     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5872     If swMajor >= 34 Then
5873         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5875         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5878         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5880     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5881     Remember "2", feature
End Sub

Private Sub Build15()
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
5924     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5927     doc.ClearSelection2 True
5928     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5929     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5930     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5938     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5941     doc.ClearSelection2 True
5942     StartSketch "XY", Nothing, 0.0#
5943     p = LocalPoint(0.0#, 0.0#, 0.0#)
5944     q = p
5945     p(0) = p(0) - 0.01#
5946     p(1) = p(1) - 0.015#
5947     q(0) = q(0) + 0.01#
5948     q(1) = q(1) + 0.015#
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
5963     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5966     doc.ClearSelection2 True
5967     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5969     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5971     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5972     Remember "1", feature
5973     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5976     doc.ClearSelection2 True
5977     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5978     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5979     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5987     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5990     doc.ClearSelection2 True
5991     StartSketch "XY", Nothing, 0.0#
5992     p = LocalPoint(0.0#, 0.0#, 0.0#)
5993     q = p
5994     p(0) = p(0) - 0.01#
5995     p(1) = p(1) - 0.015#
5996     q(0) = q(0) + 0.01#
5997     q(1) = q(1) + 0.015#
5998     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5999     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6001     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6002     EndEntity
6003     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6004     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6005     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6007     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6009     doc.SketchManager.InsertSketch True
6010     Set feature = NewestFeature()
6011     Remember "0", feature
6012     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6015     doc.ClearSelection2 True
6016     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6018     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6020     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6021     Remember "1", feature
6022     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6025     doc.ClearSelection2 True
6026     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6028     doc.InsertFeatureShell 0.0015#, False
6029     Set feature = NewestFeature()
6030     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6032     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6033     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6041     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6042     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6044     doc.ClearSelection2 True
6045     StartSketch "XY", Nothing, 0.0#
6046     p = LocalPoint(0.0#, 0.0#, 0.0#)
6047     q = p
6048     p(0) = p(0) - 0.01#
6049     p(1) = p(1) - 0.015#
6050     q(0) = q(0) + 0.01#
6051     q(1) = q(1) + 0.015#
6052     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6053     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6055     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6056     EndEntity
6057     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6058     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6059     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6061     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6063     doc.SketchManager.InsertSketch True
6064     Set feature = NewestFeature()
6065     Remember "0", feature
6066     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6069     doc.ClearSelection2 True
6070     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6072     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6074     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6075     Remember "1", feature
6076     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6079     doc.ClearSelection2 True
6080     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6082     doc.InsertFeatureShell 0.002#, False
6083     Set feature = NewestFeature()
6084     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6086     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6087     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6098     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6101     doc.ClearSelection2 True
6102     StartSketch "XY", Nothing, 0.0#
6103     p = LocalPoint(0.0#, 0.0#, 0.0#)
6104     q = LocalPoint(0.06#, 0.04#, 0.0#)
6105     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6106     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6108     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6109     EndEntity
6110     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6111     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6112     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6114     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6116     doc.SketchManager.InsertSketch True
6117     Set feature = NewestFeature()
6118     Remember "0", feature
6119     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6122     doc.ClearSelection2 True
6123     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6125     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6127     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6128     Remember "1", feature
6129     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6132     doc.ClearSelection2 True
6133     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6134     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6136     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6137     Remember "hole", feature
6138     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6139     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6141     doc.ClearSelection2 True
6142     Set axis1 = WorldAxis(1, 0, 0)
6143     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6145     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6147     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6149     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6150     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6152     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6154     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6155     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6166     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6167     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6169     doc.ClearSelection2 True
6170     StartSketch "XY", Nothing, 0.0#
6171     p = LocalPoint(0.0#, 0.0#, 0.0#)
6172     q = LocalPoint(0.06#, 0.04#, 0.0#)
6173     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6174     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6176     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6177     EndEntity
6178     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6179     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6180     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6182     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6184     doc.SketchManager.InsertSketch True
6185     Set feature = NewestFeature()
6186     Remember "0", feature
6187     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6188     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6190     doc.ClearSelection2 True
6191     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6193     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6195     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6196     Remember "1", feature
6197     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6200     doc.ClearSelection2 True
6201     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6202     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6204     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6205     Remember "hole", feature
6206     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6209     doc.ClearSelection2 True
6210     Set axis1 = WorldAxis(1, 0, 0)
6211     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6213     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6215     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6217     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6218     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6220     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6222     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6223     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6232     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6235     doc.ClearSelection2 True
6236     StartSketch "XY", Nothing, 0.0#
6237     p = LocalPoint(0.0#, 0.0#, 0.0#)
6238     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6239     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6241     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6242     EndEntity
6243     Require segment, "Sketch entity creation failed"
6244     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6246     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6248     doc.SketchManager.InsertSketch True
6249     Set feature = NewestFeature()
6250     Remember "0", feature
6251     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6252     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6254     doc.ClearSelection2 True
6255     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6257     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6259     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6260     Remember "1", feature
6261     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6264     doc.ClearSelection2 True
6265     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6266     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6268     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6269     Remember "hole", feature
6270     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6273     doc.ClearSelection2 True
6274     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6276     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6278     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6279     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6281     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6283     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6284     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6293     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6296     doc.ClearSelection2 True
6297     StartSketch "XY", Nothing, 0.0#
6298     p = LocalPoint(0.0#, 0.0#, 0.0#)
6299     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6300     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6302     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6303     EndEntity
6304     Require segment, "Sketch entity creation failed"
6305     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6307     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6309     doc.SketchManager.InsertSketch True
6310     Set feature = NewestFeature()
6311     Remember "0", feature
6312     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6315     doc.ClearSelection2 True
6316     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6318     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6320     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6321     Remember "1", feature
6322     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6325     doc.ClearSelection2 True
6326     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6327     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6329     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6330     Remember "hole", feature
6331     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6334     doc.ClearSelection2 True
6335     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6337     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6339     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6340     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6342     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6344     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6345     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6353     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6356     doc.ClearSelection2 True
6357     StartSketch "XY", Nothing, 0.0#
6358     p = LocalPoint(0.0#, 0.0#, 0.0#)
6359     q = p
6360     p(0) = p(0) - 0.01#
6361     p(1) = p(1) - 0.015#
6362     q(0) = q(0) + 0.01#
6363     q(1) = q(1) + 0.015#
6364     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6365     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6367     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6368     EndEntity
6369     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6370     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6371     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6373     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6375     doc.SketchManager.InsertSketch True
6376     Set feature = NewestFeature()
6377     Remember "0", feature
6378     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6381     doc.ClearSelection2 True
6382     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6384     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6386     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6387     Remember "1", feature
6388     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6391     doc.ClearSelection2 True
6392     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6393     p = LocalPoint(0.0#, 0.015#, 0.005#)
6394     q = p
6395     p(0) = p(0) - 0.0025#
6396     p(1) = p(1) - 0.0025#
6397     q(0) = q(0) + 0.0025#
6398     q(1) = q(1) + 0.0025#
6399     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6400     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6402     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6403     EndEntity
6404     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6405     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6406     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6408     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6410     doc.SketchManager.InsertSketch True
6411     Set feature = NewestFeature()
6412     Remember "boss_profile", feature
6413     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6416     doc.ClearSelection2 True
6417     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6419     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6421     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6422     Remember "boss", feature
6423     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6426     doc.ClearSelection2 True
6427     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6429     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6431     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6432     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6434     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6436     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6437     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6445     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6448     doc.ClearSelection2 True
6449     StartSketch "XY", Nothing, 0.0#
6450     p = LocalPoint(0.0#, 0.0#, 0.0#)
6451     q = p
6452     p(0) = p(0) - 0.01#
6453     p(1) = p(1) - 0.015#
6454     q(0) = q(0) + 0.01#
6455     q(1) = q(1) + 0.015#
6456     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6457     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6459     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6460     EndEntity
6461     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6462     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6463     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6465     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6467     doc.SketchManager.InsertSketch True
6468     Set feature = NewestFeature()
6469     Remember "0", feature
6470     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6473     doc.ClearSelection2 True
6474     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6476     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6478     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6479     Remember "1", feature
6480     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6483     doc.ClearSelection2 True
6484     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6485     p = LocalPoint(0.0#, 0.015#, 0.005#)
6486     q = p
6487     p(0) = p(0) - 0.003#
6488     p(1) = p(1) - 0.0025#
6489     q(0) = q(0) + 0.003#
6490     q(1) = q(1) + 0.0025#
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
6504     Remember "boss_profile", feature
6505     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6508     doc.ClearSelection2 True
6509     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6511     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6513     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6514     Remember "boss", feature
6515     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6518     doc.ClearSelection2 True
6519     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6521     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6523     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6524     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6526     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6528     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6529     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6538     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6541     doc.ClearSelection2 True
6542     StartSketch "XY", Nothing, 0.0#
6543     p = LocalPoint(0.0#, 0.0#, 0.0#)
6544     q = LocalPoint(0.03#, 0.0#, 0.0#)
6545     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6546     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6548     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6549     EndEntity
6550     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6552     segment.ConstructionGeometry = False
6553     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6554     p = LocalPoint(0.03#, 0.0#, 0.0#)
6555     q = LocalPoint(0.04#, 0.01#, 0.0#)
6556     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6557     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6558     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6560     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6561     EndEntity
6562     Require segment, "Sketch entity creation failed"
6563     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6564     p = LocalPoint(0.04#, 0.01#, 0.0#)
6565     q = LocalPoint(0.04#, 0.03#, 0.0#)
6566     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6567     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6569     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6570     EndEntity
6571     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6573     segment.ConstructionGeometry = False
6574     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6576     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6578     doc.SketchManager.InsertSketch True
6579     Set feature = NewestFeature()
6580     Remember "path", feature
6581     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6584     doc.ClearSelection2 True
6585     StartSketch "YZ", Nothing, 0.0#
6586     p = LocalPoint(0.0#, 0.0#, 0.0#)
6587     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6588     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6590     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6591     EndEntity
6592     Require segment, "Sketch entity creation failed"
6593     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6595     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6597     doc.SketchManager.InsertSketch True
6598     Set feature = NewestFeature()
6599     Remember "profile", feature
6600     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6601     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6603     doc.ClearSelection2 True
6604     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6606     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6607     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6609     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6611     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6612     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6621     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6624     doc.ClearSelection2 True
6625     StartSketch "XY", Nothing, 0.0#
6626     p = LocalPoint(0.0#, 0.0#, 0.0#)
6627     q = LocalPoint(0.03#, 0.0#, 0.0#)
6628     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6629     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6631     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6632     EndEntity
6633     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6635     segment.ConstructionGeometry = False
6636     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6637     p = LocalPoint(0.03#, 0.0#, 0.0#)
6638     q = LocalPoint(0.04#, 0.01#, 0.0#)
6639     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6640     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6641     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6643     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6644     EndEntity
6645     Require segment, "Sketch entity creation failed"
6646     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6647     p = LocalPoint(0.04#, 0.01#, 0.0#)
6648     q = LocalPoint(0.04#, 0.03#, 0.0#)
6649     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6650     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6652     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6653     EndEntity
6654     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6656     segment.ConstructionGeometry = False
6657     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6659     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6661     doc.SketchManager.InsertSketch True
6662     Set feature = NewestFeature()
6663     Remember "path", feature
6664     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6667     doc.ClearSelection2 True
6668     StartSketch "YZ", Nothing, 0.0#
6669     p = LocalPoint(0.0#, 0.0#, 0.0#)
6670     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6671     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6673     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6674     EndEntity
6675     Require segment, "Sketch entity creation failed"
6676     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6678     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6680     doc.SketchManager.InsertSketch True
6681     Set feature = NewestFeature()
6682     Remember "profile", feature
6683     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6684     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6686     doc.ClearSelection2 True
6687     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6689     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6690     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6692     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6694     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6695     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6704     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6707     doc.ClearSelection2 True
6708     StartSketch "XY", Nothing, 0.0#
6709     p = LocalPoint(0.0#, 0.0#, 0.0#)
6710     q = p
6711     p(0) = p(0) - 0.01#
6712     p(1) = p(1) - 0.01#
6713     q(0) = q(0) + 0.01#
6714     q(1) = q(1) + 0.01#
6715     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6716     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6718     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6719     EndEntity
6720     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6721     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6722     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6724     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6726     doc.SketchManager.InsertSketch True
6727     Set feature = NewestFeature()
6728     Remember "bottom", feature
6729     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6732     doc.ClearSelection2 True
6733     StartSketch "XY", Nothing, 0.03#
6734     p = LocalPoint(0.0#, 0.0#, 0.03#)
6735     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6736     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6738     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6739     EndEntity
6740     Require segment, "Sketch entity creation failed"
6741     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6743     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6745     doc.SketchManager.InsertSketch True
6746     Set feature = NewestFeature()
6747     Remember "top", feature
6748     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6749     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6751     doc.ClearSelection2 True
6752     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6754     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6755     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6757     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6759     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6760     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6769     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6772     doc.ClearSelection2 True
6773     StartSketch "XY", Nothing, 0.0#
6774     p = LocalPoint(0.0#, 0.0#, 0.0#)
6775     q = p
6776     p(0) = p(0) - 0.01#
6777     p(1) = p(1) - 0.01#
6778     q(0) = q(0) + 0.01#
6779     q(1) = q(1) + 0.01#
6780     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6781     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6783     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6784     EndEntity
6785     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6786     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6787     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6789     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6791     doc.SketchManager.InsertSketch True
6792     Set feature = NewestFeature()
6793     Remember "bottom", feature
6794     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6795     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6797     doc.ClearSelection2 True
6798     StartSketch "XY", Nothing, 0.04#
6799     p = LocalPoint(0.0#, 0.0#, 0.04#)
6800     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6801     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6803     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6804     EndEntity
6805     Require segment, "Sketch entity creation failed"
6806     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6808     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6810     doc.SketchManager.InsertSketch True
6811     Set feature = NewestFeature()
6812     Remember "top", feature
6813     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6816     doc.ClearSelection2 True
6817     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6819     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6820     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6822     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6824     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6825     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6834     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6835     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6837     doc.ClearSelection2 True
6838     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6840     Set feature = doc.FirstFeature()
6841     Remember "0", feature
6842     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6845     doc.ClearSelection2 True
6846     StartSketch "XY", Nothing, 0.0#
6847     p = LocalPoint(0.0#, 0.0#, 0.0#)
6848     q = p
6849     p(0) = p(0) - 0.01#
6850     p(1) = p(1) - 0.015#
6851     q(0) = q(0) + 0.01#
6852     q(1) = q(1) + 0.015#
6853     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6854     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6856     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6857     EndEntity
6858     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6859     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6860     Set widthDimension = lastDimension
6861     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6863     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6865     doc.SketchManager.InsertSketch True
6866     Set feature = NewestFeature()
6867     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6868     Set widthDimension = Nothing
6869     Remember "1", feature
6870     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6871     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6873     doc.ClearSelection2 True
6874     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6876     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6878     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6879     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6881     Set display = feature.GetFirstDisplayDimension()
6882     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6884     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6885     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6894     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6897     doc.ClearSelection2 True
6898     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6900     Set feature = doc.FirstFeature()
6901     Remember "0", feature
6902     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6905     doc.ClearSelection2 True
6906     StartSketch "XY", Nothing, 0.0#
6907     p = LocalPoint(0.0#, 0.0#, 0.0#)
6908     q = p
6909     p(0) = p(0) - 0.0125#
6910     p(1) = p(1) - 0.015#
6911     q(0) = q(0) + 0.0125#
6912     q(1) = q(1) + 0.015#
6913     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6914     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6916     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6917     EndEntity
6918     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6919     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6920     Set widthDimension = lastDimension
6921     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6923     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6925     doc.SketchManager.InsertSketch True
6926     Set feature = NewestFeature()
6927     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6928     Set widthDimension = Nothing
6929     Remember "1", feature
6930     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6933     doc.ClearSelection2 True
6934     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6936     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6938     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6939     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6941     Set display = feature.GetFirstDisplayDimension()
6942     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6944     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6945     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6952     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6955     doc.ClearSelection2 True
6956     StartSketch "XY", Nothing, 0.015#
6957     p = LocalPoint(0.0#, 0.0#, 0.015#)
6958     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6959     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6961     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6962     EndEntity
6963     Require segment, "Sketch entity creation failed"
6964     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6966     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6968     doc.SketchManager.InsertSketch True
6969     Set feature = NewestFeature()
6970     Remember "0", feature
6971     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6972     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6974     doc.ClearSelection2 True
6975     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6977     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6979     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6980     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6987     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6990     doc.ClearSelection2 True
6991     StartSketch "XY", Nothing, 0.02#
6992     p = LocalPoint(0.0#, 0.0#, 0.02#)
6993     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6994     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6996     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6997     EndEntity
6998     Require segment, "Sketch entity creation failed"
6999     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7001     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7003     doc.SketchManager.InsertSketch True
7004     Set feature = NewestFeature()
7005     Remember "0", feature
7006     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7009     doc.ClearSelection2 True
7010     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7012     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7014     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7015     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7023     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7024     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7026     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7028     doc.SketchManager.Insert3DSketch True
7029     p = Array(0.0#, 0.0#, 0.0#)
7030     q = Array(0.02#, 0.0#, 0.0#)
7031     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7032     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7034     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7035     EndEntity
7036     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7038     segment.ConstructionGeometry = False
7039     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7040     p = Array(0.02#, 0.0#, 0.0#)
7041     q = Array(0.02#, 0.02#, 0.01#)
7042     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7043     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7045     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7046     EndEntity
7047     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7049     segment.ConstructionGeometry = False
7050     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7052     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7054     doc.SketchManager.Insert3DSketch True
7055     Set feature = NewestFeature()
7056     Remember "path", feature
7057     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7060     doc.ClearSelection2 True
7061     StartSketch "YZ", Nothing, 0.0#
7062     p = LocalPoint(0.0#, 0.0#, 0.0#)
7063     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7064     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7066     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7067     EndEntity
7068     Require segment, "Sketch entity creation failed"
7069     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7071     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7073     doc.SketchManager.InsertSketch True
7074     Set feature = NewestFeature()
7075     Remember "profile", feature
7076     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7079     doc.ClearSelection2 True
7080     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7082     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7083     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7085     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7087     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7088     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7096     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7099     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7101     doc.SketchManager.Insert3DSketch True
7102     p = Array(0.0#, 0.0#, 0.0#)
7103     q = Array(0.02#, 0.0#, 0.0#)
7104     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7105     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7107     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7108     EndEntity
7109     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7111     segment.ConstructionGeometry = False
7112     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7113     p = Array(0.02#, 0.0#, 0.0#)
7114     q = Array(0.02#, 0.02#, 0.015#)
7115     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7116     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7118     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7119     EndEntity
7120     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7122     segment.ConstructionGeometry = False
7123     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7125     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7127     doc.SketchManager.Insert3DSketch True
7128     Set feature = NewestFeature()
7129     Remember "path", feature
7130     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7133     doc.ClearSelection2 True
7134     StartSketch "YZ", Nothing, 0.0#
7135     p = LocalPoint(0.0#, 0.0#, 0.0#)
7136     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7137     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7139     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7140     EndEntity
7141     Require segment, "Sketch entity creation failed"
7142     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7144     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7146     doc.SketchManager.InsertSketch True
7147     Set feature = NewestFeature()
7148     Remember "profile", feature
7149     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7152     doc.ClearSelection2 True
7153     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7155     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7156     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7158     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7160     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7161     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7170     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7173     doc.ClearSelection2 True
7174     StartSketch "XY", Nothing, 0.0#
7175     p = LocalPoint(0.0#, 0.0#, 0.0#)
7176     q = p
7177     p(0) = p(0) - 0.01#
7178     p(1) = p(1) - 0.015#
7179     q(0) = q(0) + 0.01#
7180     q(1) = q(1) + 0.015#
7181     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7182     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7184     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7185     EndEntity
7186     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7187     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7188     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7190     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7192     doc.SketchManager.InsertSketch True
7193     Set feature = NewestFeature()
7194     Remember "0", feature
7195     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7198     doc.ClearSelection2 True
7199     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7201     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7203     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7204     Remember "1", feature
7205     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7208     doc.ClearSelection2 True
7209     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7211     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7213     doc.GraphicsRedraw2
7214     Set feature = lastFeature
7215     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7224     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7227     doc.ClearSelection2 True
7228     StartSketch "XY", Nothing, 0.0#
7229     p = LocalPoint(0.0#, 0.0#, 0.0#)
7230     q = p
7231     p(0) = p(0) - 0.01#
7232     p(1) = p(1) - 0.015#
7233     q(0) = q(0) + 0.01#
7234     q(1) = q(1) + 0.015#
7235     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7236     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7238     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7239     EndEntity
7240     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7241     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7242     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7244     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7246     doc.SketchManager.InsertSketch True
7247     Set feature = NewestFeature()
7248     Remember "0", feature
7249     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7252     doc.ClearSelection2 True
7253     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7255     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7257     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7258     Remember "1", feature
7259     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7260     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7262     doc.ClearSelection2 True
7263     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7265     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7267     doc.GraphicsRedraw2
7268     Set feature = lastFeature
7269     Remember "2", feature
7270     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7273     doc.ClearSelection2 True
7274     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7276     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7278     doc.GraphicsRedraw2
7279     Set feature = lastFeature
7280     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7287     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7290     doc.ClearSelection2 True
7291     StartSketch "XY", Nothing, 0.0#
7292     p = LocalPoint(0.0#, 0.0#, 0.0#)
7293     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7294     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7296     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7297     EndEntity
7298     Require segment, "Sketch entity creation failed"
7299     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7301     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7303     doc.SketchManager.InsertSketch True
7304     Set feature = NewestFeature()
7305     Remember "0", feature
7306     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7309     doc.ClearSelection2 True
7310     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7312     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7314     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7315     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7323     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7326     doc.ClearSelection2 True
7327     StartSketch "XY", Nothing, 0.0#
7328     p = LocalPoint(0.0#, 0.0#, 0.0#)
7329     q = LocalPoint(0.1#, 0.06#, 0.0#)
7330     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7331     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7333     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7334     EndEntity
7335     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7336     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7337     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7339     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7341     doc.SketchManager.InsertSketch True
7342     Set feature = NewestFeature()
7343     Remember "0", feature
7344     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7347     doc.ClearSelection2 True
7348     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7349     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7357     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7360     doc.ClearSelection2 True
7361     StartSketch "XY", Nothing, 0.0#
7362     p = LocalPoint(0.0#, 0.0#, 0.0#)
7363     q = LocalPoint(0.1#, 0.06#, 0.0#)
7364     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7365     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7367     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7368     EndEntity
7369     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7370     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7371     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7373     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7375     doc.SketchManager.InsertSketch True
7376     Set feature = NewestFeature()
7377     Remember "0", feature
7378     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7381     doc.ClearSelection2 True
7382     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7383     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7392     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7395     doc.ClearSelection2 True
7396     StartSketch "XY", Nothing, 0.0#
7397     p = LocalPoint(0.0#, 0.0#, 0.0#)
7398     q = LocalPoint(0.1#, 0.06#, 0.0#)
7399     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7400     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7402     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7403     EndEntity
7404     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7405     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7406     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7408     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7410     doc.SketchManager.InsertSketch True
7411     Set feature = NewestFeature()
7412     Remember "0", feature
7413     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7416     doc.ClearSelection2 True
7417     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7418     Remember "1", feature
7419     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7422     doc.ClearSelection2 True
7423     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7424     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7425     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7434     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7437     doc.ClearSelection2 True
7438     StartSketch "XY", Nothing, 0.0#
7439     p = LocalPoint(0.0#, 0.0#, 0.0#)
7440     q = LocalPoint(0.1#, 0.06#, 0.0#)
7441     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7442     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7444     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7445     EndEntity
7446     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7447     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7448     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7450     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7452     doc.SketchManager.InsertSketch True
7453     Set feature = NewestFeature()
7454     Remember "0", feature
7455     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7456     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7458     doc.ClearSelection2 True
7459     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7460     Remember "1", feature
7461     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7464     doc.ClearSelection2 True
7465     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7466     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7467     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7476     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7479     doc.ClearSelection2 True
7480     StartSketch "XY", Nothing, 0.0#
7481     p = LocalPoint(0.0#, 0.0#, 0.0#)
7482     q = LocalPoint(0.1#, 0.06#, 0.0#)
7483     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7484     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7486     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7487     EndEntity
7488     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7489     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7490     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7492     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7494     doc.SketchManager.InsertSketch True
7495     Set feature = NewestFeature()
7496     Remember "0", feature
7497     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7498     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7500     doc.ClearSelection2 True
7501     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7502     Remember "1", feature
7503     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7504     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7506     doc.ClearSelection2 True
7507     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7508     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7509     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7518     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7519     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7521     doc.ClearSelection2 True
7522     StartSketch "XY", Nothing, 0.0#
7523     p = LocalPoint(0.0#, 0.0#, 0.0#)
7524     q = LocalPoint(0.1#, 0.06#, 0.0#)
7525     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7526     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7528     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7529     EndEntity
7530     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7531     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7532     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7534     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7536     doc.SketchManager.InsertSketch True
7537     Set feature = NewestFeature()
7538     Remember "0", feature
7539     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7542     doc.ClearSelection2 True
7543     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7544     Remember "1", feature
7545     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7548     doc.ClearSelection2 True
7549     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7550     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7551     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7560     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7561     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7563     doc.ClearSelection2 True
7564     StartSketch "XY", Nothing, 0.0#
7565     p = LocalPoint(0.0#, 0.0#, 0.0#)
7566     q = LocalPoint(0.1#, 0.06#, 0.0#)
7567     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7568     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7570     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7571     EndEntity
7572     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7573     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7574     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7576     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7578     doc.SketchManager.InsertSketch True
7579     Set feature = NewestFeature()
7580     Remember "0", feature
7581     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7584     doc.ClearSelection2 True
7585     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7586     Remember "1", feature
7587     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7590     doc.ClearSelection2 True
7591     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7592     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7593     Remember "2", feature
End Sub

Private Sub Build45()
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
7630     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7631     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7633     doc.ClearSelection2 True
7634     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7635     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7636     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7637     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7647     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7650     doc.ClearSelection2 True
7651     StartSketch "XY", Nothing, 0.0#
7652     p = LocalPoint(0.0#, 0.0#, 0.0#)
7653     q = LocalPoint(0.1#, 0.06#, 0.0#)
7654     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7655     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7657     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7658     EndEntity
7659     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7660     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7661     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7663     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7665     doc.SketchManager.InsertSketch True
7666     Set feature = NewestFeature()
7667     Remember "0", feature
7668     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7671     doc.ClearSelection2 True
7672     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7673     Remember "1", feature
7674     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7677     doc.ClearSelection2 True
7678     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7679     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7680     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7681     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7690     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7693     doc.ClearSelection2 True
7694     StartSketch "XY", Nothing, 0.0#
7695     p = LocalPoint(0.0#, 0.0#, 0.0#)
7696     q = LocalPoint(0.1#, 0.06#, 0.0#)
7697     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7698     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7700     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7701     EndEntity
7702     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7703     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7704     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7706     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7708     doc.SketchManager.InsertSketch True
7709     Set feature = NewestFeature()
7710     Remember "0", feature
7711     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7714     doc.ClearSelection2 True
7715     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7716     Remember "1", feature
7717     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7718     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7720     doc.ClearSelection2 True
7721     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7722     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7723     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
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
7763     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7766     doc.ClearSelection2 True
7767     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7768     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7769     Set flangeEdges(0) = segment
7770     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7771     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7772     Set flangeEdges(1) = segment
7773     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7774     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7775     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7776     Remember "2", feature
End Sub

Private Sub Build50()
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
7812     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7815     doc.ClearSelection2 True
7816     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7817     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7818     Set flangeEdges(0) = segment
7819     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7820     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7821     Set flangeEdges(1) = segment
7822     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7823     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7824     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7825     Remember "2", feature
End Sub

Private Sub Build51()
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
7861     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7864     doc.ClearSelection2 True
7865     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7866     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7867     Set flangeEdges(0) = segment
7868     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7869     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7870     Set flangeEdges(1) = segment
7871     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7872     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7873     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7874     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7883     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7886     doc.ClearSelection2 True
7887     StartSketch "XY", Nothing, 0.0#
7888     p = LocalPoint(0.0#, 0.0#, 0.0#)
7889     q = LocalPoint(0.1#, 0.06#, 0.0#)
7890     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7891     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7893     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7894     EndEntity
7895     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7896     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7897     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7899     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7901     doc.SketchManager.InsertSketch True
7902     Set feature = NewestFeature()
7903     Remember "0", feature
7904     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7907     doc.ClearSelection2 True
7908     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7909     Remember "1", feature
7910     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7913     doc.ClearSelection2 True
7914     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7915     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7916     Set flangeEdges(0) = segment
7917     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7918     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7919     Set flangeEdges(1) = segment
7920     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7921     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7922     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7923     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7932     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7933     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7935     doc.ClearSelection2 True
7936     StartSketch "XY", Nothing, 0.0#
7937     p = LocalPoint(0.0#, 0.0#, 0.0#)
7938     q = LocalPoint(0.1#, 0.06#, 0.0#)
7939     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7940     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7942     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7943     EndEntity
7944     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7945     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7946     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7948     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7950     doc.SketchManager.InsertSketch True
7951     Set feature = NewestFeature()
7952     Remember "0", feature
7953     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7956     doc.ClearSelection2 True
7957     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7958     Remember "1", feature
7959     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7962     doc.ClearSelection2 True
7963     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7964     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7965     Set flangeEdges(0) = segment
7966     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7967     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7968     Set flangeEdges(1) = segment
7969     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
7970     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7971     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7972     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7981     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7984     doc.ClearSelection2 True
7985     StartSketch "XY", Nothing, 0.0#
7986     p = LocalPoint(0.0#, 0.0#, 0.0#)
7987     q = LocalPoint(0.1#, 0.06#, 0.0#)
7988     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7989     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7991     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7992     EndEntity
7993     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7994     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7995     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7997     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7999     doc.SketchManager.InsertSketch True
8000     Set feature = NewestFeature()
8001     Remember "0", feature
8002     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8005     doc.ClearSelection2 True
8006     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8007     Remember "1", feature
8008     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8011     doc.ClearSelection2 True
8012     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8013     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8014     Set flangeEdges(0) = segment
8015     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8016     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8017     Set flangeEdges(1) = segment
8018     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8019     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8020     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8021     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8030     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8033     doc.ClearSelection2 True
8034     StartSketch "XY", Nothing, 0.0#
8035     p = LocalPoint(0.0#, 0.0#, 0.0#)
8036     q = LocalPoint(0.1#, 0.06#, 0.0#)
8037     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8038     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8040     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8041     EndEntity
8042     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8043     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8044     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8046     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8048     doc.SketchManager.InsertSketch True
8049     Set feature = NewestFeature()
8050     Remember "0", feature
8051     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8054     doc.ClearSelection2 True
8055     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8056     Remember "1", feature
8057     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8060     doc.ClearSelection2 True
8061     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8062     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8063     Remember "2", feature
8064     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8065     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8067     doc.ClearSelection2 True
8068     p = Array(0.05#, 0.06#, 0.022#)
8069     p(2) = FlangeTop(p(2), 2, 1)
8070     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8071     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
8107     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8110     doc.ClearSelection2 True
8111     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8112     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8113     Remember "2", feature
8114     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8117     doc.ClearSelection2 True
8118     p = Array(0.05#, 0.06#, 0.022#)
8119     p(2) = FlangeTop(p(2), 2, 1)
8120     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8121     Remember "3", feature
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
8142     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8145     doc.ClearSelection2 True
8146     StartSketch "XY", Nothing, 0.0#
8147     p = LocalPoint(0.0#, 0.0#, 0.0#)
8148     q = LocalPoint(0.1#, 0.06#, 0.0#)
8149     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8150     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8152     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8153     EndEntity
8154     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8155     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8156     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8158     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8160     doc.SketchManager.InsertSketch True
8161     Set feature = NewestFeature()
8162     Remember "0", feature
8163     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8166     doc.ClearSelection2 True
8167     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8168     Remember "1", feature
8169     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8172     doc.ClearSelection2 True
8173     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8174     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8175     Remember "2", feature
8176     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8179     doc.ClearSelection2 True
8180     p = Array(0.05#, 0.06#, 0.022#)
8181     p(2) = FlangeTop(p(2), 2, 1)
8182     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8183     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8192     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8195     doc.ClearSelection2 True
8196     StartSketch "XY", Nothing, 0.0#
8197     p = LocalPoint(0.0#, 0.0#, 0.0#)
8198     q = LocalPoint(0.1#, 0.06#, 0.0#)
8199     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8200     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8202     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8203     EndEntity
8204     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8205     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8206     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8208     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8210     doc.SketchManager.InsertSketch True
8211     Set feature = NewestFeature()
8212     Remember "0", feature
8213     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8214     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8216     doc.ClearSelection2 True
8217     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8218     Remember "1", feature
8219     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8220     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8222     doc.ClearSelection2 True
8223     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8224     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8225     Remember "2", feature
8226     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8229     doc.ClearSelection2 True
8230     p = Array(0.05#, 0.06#, 0.022#)
8231     p(2) = FlangeTop(p(2), 2, 1)
8232     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8233     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8242     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8245     doc.ClearSelection2 True
8246     StartSketch "XY", Nothing, 0.0#
8247     p = LocalPoint(0.0#, 0.0#, 0.0#)
8248     q = LocalPoint(0.1#, 0.06#, 0.0#)
8249     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8250     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8252     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8253     EndEntity
8254     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8255     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8256     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8258     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8260     doc.SketchManager.InsertSketch True
8261     Set feature = NewestFeature()
8262     Remember "0", feature
8263     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8264     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8266     doc.ClearSelection2 True
8267     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8268     Remember "1", feature
8269     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8272     doc.ClearSelection2 True
8273     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8274     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8275     Set flangeEdges(0) = segment
8276     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8277     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8278     Set flangeEdges(1) = segment
8279     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8280     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8281     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8282     Remember "2", feature
8283     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8286     doc.ClearSelection2 True
8287     Set feature = FoldedFlatPattern()
8288     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8297     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8300     doc.ClearSelection2 True
8301     StartSketch "XY", Nothing, 0.0#
8302     p = LocalPoint(0.0#, 0.0#, 0.0#)
8303     q = LocalPoint(0.1#, 0.06#, 0.0#)
8304     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8305     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8307     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8308     EndEntity
8309     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8310     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8311     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8313     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8315     doc.SketchManager.InsertSketch True
8316     Set feature = NewestFeature()
8317     Remember "0", feature
8318     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8319     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8321     doc.ClearSelection2 True
8322     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8323     Remember "1", feature
8324     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8327     doc.ClearSelection2 True
8328     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8329     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8330     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8339     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8342     doc.ClearSelection2 True
8343     StartSketch "XY", Nothing, 0.0#
8344     p = LocalPoint(0.0#, 0.0#, 0.0#)
8345     q = LocalPoint(0.1#, 0.06#, 0.0#)
8346     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8347     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8349     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8350     EndEntity
8351     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8352     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8353     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8355     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8357     doc.SketchManager.InsertSketch True
8358     Set feature = NewestFeature()
8359     Remember "0", feature
8360     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8363     doc.ClearSelection2 True
8364     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8365     Remember "1", feature
8366     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8367     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8369     doc.ClearSelection2 True
8370     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8371     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8372     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8381     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8384     doc.ClearSelection2 True
8385     StartSketch "XY", Nothing, 0.0#
8386     p = LocalPoint(0.0#, 0.0#, 0.0#)
8387     q = LocalPoint(0.1#, 0.06#, 0.0#)
8388     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8389     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8391     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8392     EndEntity
8393     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8394     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8395     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8397     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8399     doc.SketchManager.InsertSketch True
8400     Set feature = NewestFeature()
8401     Remember "0", feature
8402     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8403     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8405     doc.ClearSelection2 True
8406     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8407     Remember "1", feature
8408     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8411     doc.ClearSelection2 True
8412     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8413     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8414     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8423     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8426     doc.ClearSelection2 True
8427     StartSketch "XY", Nothing, 0.0#
8428     p = LocalPoint(0.0#, 0.0#, 0.0#)
8429     q = LocalPoint(0.1#, 0.06#, 0.0#)
8430     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8431     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8433     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8434     EndEntity
8435     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8436     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8437     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8439     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8441     doc.SketchManager.InsertSketch True
8442     Set feature = NewestFeature()
8443     Remember "0", feature
8444     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8447     doc.ClearSelection2 True
8448     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8449     Remember "1", feature
8450     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8453     doc.ClearSelection2 True
8454     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8455     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8456     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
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
8491     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8496     doc.ClearSelection2 True
8497     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8498     Set feature = BreakCornerFeature(0.003#)
8499     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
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
8534     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8537     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8539     doc.ClearSelection2 True
8540     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8541     Set feature = BreakCornerFeature(0.005#)
8542     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8550     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8553     doc.ClearSelection2 True
8554     StartSketch "XY", Nothing, 0.0#
8555     p = LocalPoint(0.0#, 0.0#, 0.0#)
8556     q = LocalPoint(0.1#, 0.06#, 0.0#)
8557     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8558     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8560     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8561     EndEntity
8562     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8563     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8564     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8566     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8568     doc.SketchManager.InsertSketch True
8569     Set feature = NewestFeature()
8570     Remember "0", feature
8571     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8574     doc.ClearSelection2 True
8575     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8576     Remember "1", feature
8577     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8580     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8582     doc.ClearSelection2 True
8583     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8584     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8585     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8586     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8587     Set feature = BreakCornerFeature(0.003#)
8588     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8597     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8600     doc.ClearSelection2 True
8601     StartSketch "XY", Nothing, 0.0#
8602     p = LocalPoint(0.0#, 0.0#, 0.0#)
8603     q = LocalPoint(0.1#, 0.06#, 0.0#)
8604     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8605     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8607     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8608     EndEntity
8609     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8610     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8611     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8613     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8615     doc.SketchManager.InsertSketch True
8616     Set feature = NewestFeature()
8617     Remember "0", feature
8618     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8621     doc.ClearSelection2 True
8622     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8623     Remember "1", feature
8624     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8627     doc.ClearSelection2 True
8628     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8629     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8631     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8632     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8643     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8646     doc.ClearSelection2 True
8647     StartSketch "XY", Nothing, 0.0#
8648     p = LocalPoint(0.0#, 0.0#, 0.0#)
8649     q = LocalPoint(0.1#, 0.06#, 0.0#)
8650     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8651     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8653     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8654     EndEntity
8655     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8656     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8657     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8659     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8661     doc.SketchManager.InsertSketch True
8662     Set feature = NewestFeature()
8663     Remember "0", feature
8664     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8667     doc.ClearSelection2 True
8668     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8669     Remember "1", feature
8670     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8673     doc.ClearSelection2 True
8674     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8675     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8677     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8678     Remember "hole", feature
8679     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8682     doc.ClearSelection2 True
8683     Set axis1 = WorldAxis(1, 0, 0)
8684     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8686     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8688     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8690     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8691     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8693     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8695     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8696     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
8734     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8737     doc.ClearSelection2 True
8738     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8739     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8741     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8742     Remember "hole", feature
8743     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8746     doc.ClearSelection2 True
8747     Set axis1 = WorldAxis(1, 0, 0)
8748     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8750     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8752     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8754     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8755     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8757     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8759     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8760     Remember "pattern", feature
8761     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8762     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8764     doc.ClearSelection2 True
8765     Set feature = ReferencePlane("YZ", 0.05#)
8766     Remember "4", feature
8767     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8770     doc.ClearSelection2 True
8771     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8773     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8775     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8776     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8778     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8779     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8781     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8783     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8784     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8795     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8798     doc.ClearSelection2 True
8799     StartSketch "XY", Nothing, 0.0#
8800     p = LocalPoint(0.0#, 0.0#, 0.0#)
8801     q = LocalPoint(0.1#, 0.06#, 0.0#)
8802     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8803     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8805     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8806     EndEntity
8807     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8808     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8809     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8811     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8813     doc.SketchManager.InsertSketch True
8814     Set feature = NewestFeature()
8815     Remember "0", feature
8816     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8819     doc.ClearSelection2 True
8820     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8821     Remember "1", feature
8822     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8825     doc.ClearSelection2 True
8826     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8827     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8829     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8830     Remember "hole", feature
8831     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8834     doc.ClearSelection2 True
8835     Set axis1 = WorldAxis(1, 0, 0)
8836     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8838     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8840     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8842     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8843     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8845     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8847     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8848     Remember "pattern", feature
8849     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8852     doc.ClearSelection2 True
8853     Set feature = ReferencePlane("YZ", 0.05#)
8854     Remember "4", feature
8855     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8858     doc.ClearSelection2 True
8859     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8861     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8863     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8864     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8866     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8867     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8869     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8871     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8872     Remember "5", feature
8873     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8876     doc.ClearSelection2 True
8877     Set feature = FoldedFlatPattern()
8878     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8884     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8887     doc.ClearSelection2 True
8888     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8889     Set feature = InsertComponent("P01a", "block", transform, True)
8890     Remember "0", feature
8891     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8892     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8894     doc.ClearSelection2 True
8895     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8896     Set feature = InsertComponent("P02a", "ring", transform, False)
8897     Remember "1", feature
End Sub

Private Sub Build75()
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
8917     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8920     doc.ClearSelection2 True
8921     Set feature = components("block")
8922     Ground feature, False
8923     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8929     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8930     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8932     doc.ClearSelection2 True
8933     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8934     Set feature = InsertComponent("P01a", "block", transform, True)
8935     Remember "0", feature
8936     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8939     doc.ClearSelection2 True
8940     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8941     Set feature = InsertComponent("P02a", "ring", transform, False)
8942     Remember "1", feature
8943     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8944     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8946     doc.ClearSelection2 True
8947     Set feature = components("ring")
8948     Ground feature, True
8949     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8955     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8958     doc.ClearSelection2 True
8959     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8960     Set feature = InsertComponent("P01a", "block", transform, True)
8961     Remember "0", feature
8962     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8965     doc.ClearSelection2 True
8966     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8967     Set feature = InsertComponent("P02a", "ring", transform, False)
8968     Remember "1", feature
8969     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8972     doc.ClearSelection2 True
8973     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8975     feature.Visible = 0
8976     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8982     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8985     doc.ClearSelection2 True
8986     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8987     Set feature = InsertComponent("P01a", "block", transform, True)
8988     Remember "0", feature
8989     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8992     doc.ClearSelection2 True
8993     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8994     Set feature = InsertComponent("P02a", "ring", transform, False)
8995     Remember "1", feature
8996     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8997     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8999     doc.ClearSelection2 True
9000     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9002     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9003     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9009     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9012     doc.ClearSelection2 True
9013     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9014     Set feature = InsertComponent("P01a", "block", transform, True)
9015     Remember "0", feature
9016     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9019     doc.ClearSelection2 True
9020     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9021     Set feature = InsertComponent("P02a", "ring", transform, False)
9022     Remember "1", feature
9023     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9024     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9026     doc.ClearSelection2 True
9027     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9029     doc.ClearSelection2 True
9030     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9031     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9032     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9033     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9039     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9042     doc.ClearSelection2 True
9043     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9044     Set feature = InsertComponent("P01a", "block", transform, True)
9045     Remember "0", feature
9046     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9049     doc.ClearSelection2 True
9050     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9051     Set feature = InsertComponent("P02a", "ring", transform, False)
9052     Remember "1", feature
9053     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9056     doc.ClearSelection2 True
9057     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9059     doc.ClearSelection2 True
9060     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9061     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9062     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9063     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9069     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9072     doc.ClearSelection2 True
9073     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9074     Set feature = InsertComponent("P01a", "block", transform, True)
9075     Remember "0", feature
9076     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9079     doc.ClearSelection2 True
9080     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9081     Set feature = InsertComponent("P02a", "ring", transform, False)
9082     Remember "1", feature
9083     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9086     doc.ClearSelection2 True
9087     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9089     doc.ClearSelection2 True
9090     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9091     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9092     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9093     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
9099     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9102     doc.ClearSelection2 True
9103     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9104     Set feature = InsertComponent("P01a", "block", transform, True)
9105     Remember "0", feature
9106     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9109     doc.ClearSelection2 True
9110     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9111     Set feature = InsertComponent("P02a", "ring", transform, False)
9112     Remember "1", feature
9113     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9116     doc.ClearSelection2 True
9117     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9119     doc.ClearSelection2 True
9120     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9121     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9122     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9123     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9129     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9132     doc.ClearSelection2 True
9133     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9134     Set feature = InsertComponent("P01a", "block", transform, True)
9135     Remember "0", feature
9136     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9139     doc.ClearSelection2 True
9140     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9141     Set feature = InsertComponent("P02a", "ring", transform, False)
9142     Remember "1", feature
9143     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9146     doc.ClearSelection2 True
9147     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9149     doc.ClearSelection2 True
9150     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9151     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9152     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9153     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
9159     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9162     doc.ClearSelection2 True
9163     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9164     Set feature = InsertComponent("P01a", "block", transform, True)
9165     Remember "0", feature
9166     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9167     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9169     doc.ClearSelection2 True
9170     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9171     Set feature = InsertComponent("P02a", "ring", transform, False)
9172     Remember "1", feature
9173     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9176     doc.ClearSelection2 True
9177     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9179     doc.ClearSelection2 True
9180     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9181     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9182     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9183     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9189     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9192     doc.ClearSelection2 True
9193     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9194     Set feature = InsertComponent("P03a", "P03a", transform, True)
9195     Remember "0", feature
9196     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9199     doc.ClearSelection2 True
9200     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9201     Set feature = InsertComponent("P16a", "P16a", transform, False)
9202     Remember "1", feature
9203     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9206     doc.ClearSelection2 True
9207     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9209     doc.ClearSelection2 True
9210     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9211     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9212     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9213     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9215     doc.ClearSelection2 True
9216     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9217     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9218     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9219     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9225     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9228     doc.ClearSelection2 True
9229     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9230     Set feature = InsertComponent("P03a", "P03a", transform, True)
9231     Remember "0", feature
9232     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9235     doc.ClearSelection2 True
9236     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9237     Set feature = InsertComponent("P16a", "P16a", transform, False)
9238     Remember "1", feature
9239     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9242     doc.ClearSelection2 True
9243     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9245     doc.ClearSelection2 True
9246     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9247     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9248     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9249     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9251     doc.ClearSelection2 True
9252     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9253     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9254     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9255     Remember "2", feature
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
9267     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9270     doc.ClearSelection2 True
9271     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9272     Set feature = InsertComponent("P01a", "P01a", transform, True)
9273     Remember "0", feature
9274     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9277     doc.ClearSelection2 True
9278     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9279     Set feature = InsertComponent("P16a", "P16a", transform, False)
9280     Remember "1", feature
9281     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9284     doc.ClearSelection2 True
9285     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9286     tangentTry = 0
9287     tangentAlign = 1
9288     tangentLog = ""
9289     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9291         doc.ClearSelection2 True
9292         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9293         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9294         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9295         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9296         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9297         If tangentOk Then Exit Do
9298         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9299         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9301         doc.EditUndo2 1
9302         tangentAlign = 1 - tangentAlign
9303         tangentTry = tangentTry + 1
    Loop
9305     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9306     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9307     Remember "2", feature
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
9319     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9322     doc.ClearSelection2 True
9323     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9324     Set feature = InsertComponent("P01a", "P01a", transform, True)
9325     Remember "0", feature
9326     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9329     doc.ClearSelection2 True
9330     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9331     Set feature = InsertComponent("P16a", "P16a", transform, False)
9332     Remember "1", feature
9333     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9334     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9336     doc.ClearSelection2 True
9337     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9338     tangentTry = 0
9339     tangentAlign = 0
9340     tangentLog = ""
9341     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9343         doc.ClearSelection2 True
9344         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9345         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9346         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9347         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9348         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9349         If tangentOk Then Exit Do
9350         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9351         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9353         doc.EditUndo2 1
9354         tangentAlign = 1 - tangentAlign
9355         tangentTry = tangentTry + 1
    Loop
9357     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9358     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9359     Remember "2", feature
End Sub

Private Sub Build89()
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
9382     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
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
9402     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9403     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9412     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9415     doc.ClearSelection2 True
9416     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9417     Set feature = InsertComponent("P01a", "block", transform, True)
9418     Remember "0", feature
9419     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9422     doc.ClearSelection2 True
9423     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9424     Set feature = InsertComponent("P02a", "ring", transform, False)
9425     Remember "1", feature
9426     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9429     doc.ClearSelection2 True
9430     Set axis1 = WorldAxis(1, 0, 0)
9431     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9433     doc.ClearSelection2 True
9434     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9436     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9438     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9440     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9442     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9444     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9446     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9447     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9453     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9454     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9456     doc.ClearSelection2 True
9457     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9458     Set feature = InsertComponent("P01a", "block", transform, True)
9459     Remember "0", feature
9460     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9463     doc.ClearSelection2 True
9464     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9465     Set feature = InsertComponent("P02a", "ring", transform, False)
9466     Remember "1", feature
9467     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9470     doc.ClearSelection2 True
9471     AddConfigurationState "second", Array("ring"), "master"
9472     Set feature = lastFeature
9473     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9479     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9482     doc.ClearSelection2 True
9483     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9484     Set feature = InsertComponent("P01a", "block", transform, True)
9485     Remember "0", feature
9486     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9487     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9489     doc.ClearSelection2 True
9490     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9491     Set feature = InsertComponent("P02a", "ring", transform, False)
9492     Remember "1", feature
9493     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9496     doc.ClearSelection2 True
9497     AddConfigurationState "second", Array("ring"), "second"
9498     Set feature = lastFeature
9499     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9505     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9508     doc.ClearSelection2 True
9509     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9510     Set feature = InsertComponent("P01a", "block", transform, True)
9511     Remember "0", feature
9512     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9515     doc.ClearSelection2 True
9516     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9517     Set feature = InsertComponent("P02a", "ring", transform, False)
9518     Remember "1", feature
9519     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9522     doc.ClearSelection2 True
9523     AddDisplayStateState "View1", Array("ring"), "Default"
9524     Set feature = lastFeature
9525     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9531     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9534     doc.ClearSelection2 True
9535     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9536     Set feature = InsertComponent("P01a", "block", transform, True)
9537     Remember "0", feature
9538     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9541     doc.ClearSelection2 True
9542     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9543     Set feature = InsertComponent("P02a", "ring", transform, False)
9544     Remember "1", feature
9545     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9548     doc.ClearSelection2 True
9549     AddDisplayStateState "View1", Array("ring"), "View1"
9550     Set feature = lastFeature
9551     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9558     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9561     doc.ClearSelection2 True
9562     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9563     Set feature = InsertComponent("P01a", "block", transform, True)
9564     Remember "0", feature
9565     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9568     doc.ClearSelection2 True
9569     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9570     Set feature = InsertComponent("P02a", "ring", transform, False)
9571     Remember "1", feature
9572     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9575     doc.ClearSelection2 True
9576     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9578     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9580     doc.GraphicsRedraw2
9581     Set feature = lastFeature
9582     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9589     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9592     doc.ClearSelection2 True
9593     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9594     Set feature = InsertComponent("P01a", "block", transform, True)
9595     Remember "0", feature
9596     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9599     doc.ClearSelection2 True
9600     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9601     Set feature = InsertComponent("P02a", "ring", transform, False)
9602     Remember "1", feature
9603     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9606     doc.ClearSelection2 True
9607     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9609     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9611     doc.GraphicsRedraw2
9612     Set feature = lastFeature
9613     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9620     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9623     doc.ClearSelection2 True
9624     StartSketch "XZ", Nothing, 0.0#
9625     p = LocalPoint(0.0#, 0.0#, 0.0#)
9626     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9627     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9629     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9630     EndEntity
9631     Require segment, "Sketch entity creation failed"
9632     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9634     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9636     doc.SketchManager.InsertSketch True
9637     Set feature = NewestFeature()
9638     Remember "axis_circle", feature
9639     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9642     doc.ClearSelection2 True
9643     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9644     Remember "curve", feature
9645     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9648     doc.ClearSelection2 True
9649     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9650     Remember "profile_plane", feature
9651     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9652     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9654     doc.ClearSelection2 True
9655     StartSketchOnFeature Ref("profile_plane")
9656     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9657     VerifyProfilePlane
9658     ProfileCentre p
9659     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9660     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9662     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9663     EndEntity
9664     Require segment, "Sketch entity creation failed"
9665     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9666     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9668     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9670     doc.SketchManager.InsertSketch True
9671     Set feature = NewestFeature()
9672     Remember "profile", feature
9673     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9676     doc.ClearSelection2 True
9677     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9679     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9680     Set feature = Ref("curve")
9681     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9683     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9684     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9691     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9694     doc.ClearSelection2 True
9695     StartSketch "XZ", Nothing, 0.0#
9696     p = LocalPoint(0.0#, 0.0#, 0.0#)
9697     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9698     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9700     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9701     EndEntity
9702     Require segment, "Sketch entity creation failed"
9703     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9705     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9707     doc.SketchManager.InsertSketch True
9708     Set feature = NewestFeature()
9709     Remember "axis_circle", feature
9710     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9713     doc.ClearSelection2 True
9714     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9715     Remember "curve", feature
9716     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9719     doc.ClearSelection2 True
9720     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9721     Remember "profile_plane", feature
9722     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9725     doc.ClearSelection2 True
9726     StartSketchOnFeature Ref("profile_plane")
9727     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9728     VerifyProfilePlane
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

Private Sub Build99()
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
9781     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9782     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9784     doc.ClearSelection2 True
9785     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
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
9798     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9799     VerifyProfilePlane
9800     ProfileCentre p
9801     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9802     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9804     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9805     EndEntity
9806     Require segment, "Sketch entity creation failed"
9807     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9808     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9810     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9812     doc.SketchManager.InsertSketch True
9813     Set feature = NewestFeature()
9814     Remember "profile", feature
9815     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9818     doc.ClearSelection2 True
9819     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9821     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9822     Set feature = Ref("curve")
9823     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9825     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9826     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9833     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9836     doc.ClearSelection2 True
9837     StartSketch "XZ", Nothing, 0.0#
9838     p = LocalPoint(0.0#, 0.0#, 0.0#)
9839     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9840     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9842     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9843     EndEntity
9844     Require segment, "Sketch entity creation failed"
9845     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9849     doc.SketchManager.InsertSketch True
9850     Set feature = NewestFeature()
9851     Remember "axis_circle", feature
9852     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9855     doc.ClearSelection2 True
9856     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9857     Remember "curve", feature
9858     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9861     doc.ClearSelection2 True
9862     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9863     Remember "profile_plane", feature
9864     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9867     doc.ClearSelection2 True
9868     StartSketchOnFeature Ref("profile_plane")
9869     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9870     VerifyProfilePlane
9871     ProfileCentre p
9872     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9873     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9875     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9876     EndEntity
9877     Require segment, "Sketch entity creation failed"
9878     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9879     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9881     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9883     doc.SketchManager.InsertSketch True
9884     Set feature = NewestFeature()
9885     Remember "profile", feature
9886     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9889     doc.ClearSelection2 True
9890     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9892     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9893     Set feature = Ref("curve")
9894     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9896     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9897     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9904     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9907     doc.ClearSelection2 True
9908     StartSketch "XZ", Nothing, 0.0#
9909     p = LocalPoint(0.0#, 0.0#, 0.0#)
9910     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9911     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9913     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9914     EndEntity
9915     Require segment, "Sketch entity creation failed"
9916     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9918     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9920     doc.SketchManager.InsertSketch True
9921     Set feature = NewestFeature()
9922     Remember "axis_circle", feature
9923     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9926     doc.ClearSelection2 True
9927     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9928     Remember "curve", feature
9929     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9930     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9932     doc.ClearSelection2 True
9933     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9934     Remember "profile_plane", feature
9935     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9938     doc.ClearSelection2 True
9939     StartSketchOnFeature Ref("profile_plane")
9940     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9941     VerifyProfilePlane
9942     ProfileCentre p
9943     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9944     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9946     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9947     EndEntity
9948     Require segment, "Sketch entity creation failed"
9949     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9950     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9952     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9954     doc.SketchManager.InsertSketch True
9955     Set feature = NewestFeature()
9956     Remember "profile", feature
9957     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9960     doc.ClearSelection2 True
9961     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9963     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9964     Set feature = Ref("curve")
9965     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9967     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9968     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9975     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9976     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9978     doc.ClearSelection2 True
9979     StartSketch "XZ", Nothing, 0.0#
9980     p = LocalPoint(0.0#, 0.0#, 0.0#)
9981     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9982     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9984     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9985     EndEntity
9986     Require segment, "Sketch entity creation failed"
9987     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9991     doc.SketchManager.InsertSketch True
9992     Set feature = NewestFeature()
9993     Remember "axis_circle", feature
9994     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9997     doc.ClearSelection2 True
9998     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9999     Remember "curve", feature
10000     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10003     doc.ClearSelection2 True
10004     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10005     Remember "profile_plane", feature
10006     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10009     doc.ClearSelection2 True
10010     StartSketchOnFeature Ref("profile_plane")
10011     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10012     VerifyProfilePlane
10013     ProfileCentre p
10014     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10015     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10017     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10018     EndEntity
10019     Require segment, "Sketch entity creation failed"
10020     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10021     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10023     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10025     doc.SketchManager.InsertSketch True
10026     Set feature = NewestFeature()
10027     Remember "profile", feature
10028     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10029     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10031     doc.ClearSelection2 True
10032     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10034     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10035     Set feature = Ref("curve")
10036     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10038     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10039     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10046     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10049     doc.ClearSelection2 True
10050     StartSketch "XZ", Nothing, 0.0#
10051     p = LocalPoint(0.0#, 0.0#, 0.0#)
10052     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10053     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10055     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10056     EndEntity
10057     Require segment, "Sketch entity creation failed"
10058     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10060     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10062     doc.SketchManager.InsertSketch True
10063     Set feature = NewestFeature()
10064     Remember "axis_circle", feature
10065     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10066     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10068     doc.ClearSelection2 True
10069     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10070     Remember "curve", feature
10071     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10074     doc.ClearSelection2 True
10075     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10076     Remember "profile_plane", feature
10077     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10080     doc.ClearSelection2 True
10081     StartSketchOnFeature Ref("profile_plane")
10082     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10083     VerifyProfilePlane
10084     ProfileCentre p
10085     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10086     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10088     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10089     EndEntity
10090     Require segment, "Sketch entity creation failed"
10091     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10092     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10094     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10096     doc.SketchManager.InsertSketch True
10097     Set feature = NewestFeature()
10098     Remember "profile", feature
10099     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10102     doc.ClearSelection2 True
10103     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10105     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10106     Set feature = Ref("curve")
10107     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10109     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10110     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10117     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10120     doc.ClearSelection2 True
10121     StartSketch "XZ", Nothing, 0.0#
10122     p = LocalPoint(0.0#, 0.0#, 0.0#)
10123     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10124     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10126     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10127     EndEntity
10128     Require segment, "Sketch entity creation failed"
10129     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10131     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10133     doc.SketchManager.InsertSketch True
10134     Set feature = NewestFeature()
10135     Remember "axis_circle", feature
10136     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10139     doc.ClearSelection2 True
10140     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10141     Remember "curve", feature
10142     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10145     doc.ClearSelection2 True
10146     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10147     Remember "profile_plane", feature
10148     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10151     doc.ClearSelection2 True
10152     StartSketchOnFeature Ref("profile_plane")
10153     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10154     VerifyProfilePlane
10155     ProfileCentre p
10156     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10157     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10159     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10160     EndEntity
10161     Require segment, "Sketch entity creation failed"
10162     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10163     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10165     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10167     doc.SketchManager.InsertSketch True
10168     Set feature = NewestFeature()
10169     Remember "profile", feature
10170     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10173     doc.ClearSelection2 True
10174     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10176     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10177     Set feature = Ref("curve")
10178     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10180     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10181     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10190     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10193     doc.ClearSelection2 True
10194     StartSketch "XZ", Nothing, 0.0#
10195     p = LocalPoint(0.0#, 0.0#, 0.0#)
10196     q = LocalPoint(0.04#, 0.0#, 0.0#)
10197     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10198     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10200     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10201     EndEntity
10202     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10204     segment.ConstructionGeometry = False
10205     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10206     p = LocalPoint(0.04#, 0.0#, 0.0#)
10207     q = LocalPoint(0.04#, 0.0#, 0.005#)
10208     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10209     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10211     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10212     EndEntity
10213     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10215     segment.ConstructionGeometry = False
10216     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10217     p = LocalPoint(0.04#, 0.0#, 0.005#)
10218     q = LocalPoint(0.005#, 0.0#, 0.005#)
10219     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10220     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10222     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10223     EndEntity
10224     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10226     segment.ConstructionGeometry = False
10227     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10228     p = LocalPoint(0.005#, 0.0#, 0.005#)
10229     q = LocalPoint(0.005#, 0.0#, 0.03#)
10230     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10231     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10233     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10234     EndEntity
10235     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10237     segment.ConstructionGeometry = False
10238     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10239     p = LocalPoint(0.005#, 0.0#, 0.03#)
10240     q = LocalPoint(0.0#, 0.0#, 0.03#)
10241     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10242     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10244     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10245     EndEntity
10246     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10248     segment.ConstructionGeometry = False
10249     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10250     p = LocalPoint(0.0#, 0.0#, 0.03#)
10251     q = LocalPoint(0.0#, 0.0#, 0.0#)
10252     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10253     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10255     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10256     EndEntity
10257     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10259     segment.ConstructionGeometry = False
10260     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10262     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10264     doc.SketchManager.InsertSketch True
10265     Set feature = NewestFeature()
10266     Remember "0", feature
10267     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10270     doc.ClearSelection2 True
10271     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10273     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10275     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10276     Remember "1", feature
10277     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10278     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10280     doc.ClearSelection2 True
10281     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10282     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10284     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10285     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10290     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10293     doc.ClearSelection2 True
10294     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10295     Set feature = doc
10296     Remember "0", feature
End Sub
