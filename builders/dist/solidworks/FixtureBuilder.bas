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
146     On Error GoTo Fatal
147     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
149     Set app = Application.SldWorks
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
151     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
152         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
153             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
155             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
159     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
160     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
162     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
164     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
165     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
167     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
169     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
170     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
172     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
174     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
175     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
177     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
179     revision = app.RevisionNumber()
180     pieces = Split(revision, ".")
181     swMajor = CLng(pieces(0))
182     version = CStr(CLng(pieces(0)) + 1992)
183     build = "0"
184     If UBound(pieces) > 0 Then
185         build = pieces(1)
186         For i = 2 To UBound(pieces)
187             build = build & "-" & pieces(i)
        Next i
    End If
190     target = OUTPUT_FOLDER
191     Set fs = CreateObject("Scripting.FileSystemObject")
192     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
195         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
197         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
200     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
202     folder = fs.BuildPath(target, root)
203     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
205     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
206         attempt = attempt + 1
207         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
209         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
212     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
214     oldStep = app.GetUserPreferenceIntegerValue(78)
215     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
217     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
218     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
220     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
221     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
222     Set skipBuilt = CreateObject("Scripting.Dictionary")
223     runBuild = build
224     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
225         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
227         FindBuilt target, root, version, build
228         ResolveSkips folder
    End If
230     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
232         If skipBuilt.Exists(DesignId(i)) Then
233             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
235             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
238     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
240     Set shellApp = CreateObject("WScript.Shell")
241     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
245     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
246     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
247     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
248     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
251     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
252     On Error Resume Next
253     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
254     Resume Cleanup
Cleanup:
256     On Error Resume Next
257     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
259     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
260     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
261     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
263     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
264     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
265     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
267     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
268     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
269     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
271     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
272     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
273     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
275     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
276     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
277     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
286     On Error GoTo Failed
287     Set doc = Nothing
288     Set loadedDocs = Nothing
289     probesJson = "": probeKept = "": probeCandidate = "": probeNote = "": attemptFiles = "[]"
290     attemptErrorsSaved = False
291     started = Timer
292     identity = DesignId(index)
293     currentIdentity = identity
294     Set mitigations = CreateObject("Scripting.Dictionary")
295     Set primaryFailures = CreateObject("Scripting.Dictionary")
296     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
297     matrixLogged = False
298     drivenCount = 0
299     Set widthDimension = Nothing
300     apiInputs = "": callInputs = ""
301     stepLabel = identity & ": preflight"
302     status = "failed"
303     files = "[]"
304     currentFolder = folder
305     message = Unsupported(index)
306     If Len(message) = 0 Then message = MissingDependency(index, folder)
307     If Len(message) = 0 Then message = VersionGate(index, major)
308     If major < 26 Then message = "needs SolidWorks 2018+"
309     If Len(message) > 0 Then
310         status = "not_scripted"
311         GoTo Finished
    End If
313     If CandidateCount(index) = 0 Then
314         AttemptDesign index, folder, True
315         status = "ok"
316         files = attemptFiles
    Else
318         RunProbes index, folder, started, status, message, files
    End If
320     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
323     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
324     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
325     status = "failed"
326     files = "[]"
327     Resume Finished
Finished:
329     On Error GoTo ReportFailed
330     priorRows = resultRows
331     If Len(priorRows) > 0 Then priorRows = priorRows & ","
332     GoSub PersistRow
333     On Error GoTo CleanupFailed
334     EndEntity
335     If status <> "ok" Then
336         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
338         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
340         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
342         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
344         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
346         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
348     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
350         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
352         app.CloseDoc doc.GetTitle()
    End If
354     Set doc = Nothing
355     If Not loadedDocs Is Nothing Then
356         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
358             app.CloseDoc CStr(title)
        Next title
    End If
361     Set loadedDocs = Nothing
362     On Error GoTo ReportFailed
363     GoSub PersistRow
364     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
365     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
368     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
369     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
370     status = "failed"
371     files = "[]"
372     GoSub PersistRow
373     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
376     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
378     elapsed = Timer - started
379     If elapsed < 0 Then elapsed = elapsed + 86400#
380     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".")
384     If CandidateCount(index) > 0 And status <> "not_scripted" Then
385         resultRow = resultRow & ",""probes"":[" & probesJson & "],""probe_kept"":" & IIf(Len(probeKept) > 0, Quote(probeKept), "null")
    End If
387     resultRow = resultRow & "}"
388     resultRows = priorRows & resultRow
389     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
390     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
395     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
397     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
399     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
401     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
403     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
405     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
407     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
413     i = 1
414     Do While i <= Len(row)
415         c = Mid$(row, i, 1)
416         If c = "{" Then
417             depth = depth + 1
        ElseIf c = "}" Then
419             depth = depth - 1
        ElseIf c = Chr$(34) Then
421             token = ""
422             i = i + 1
423             Do While i <= Len(row)
424                 c = Mid$(row, i, 1)
425                 If c = "\" Then
426                     i = i + 1
427                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
429                     Exit Do
                Else
431                     token = token & c
                End If
433                 i = i + 1
            Loop
435             j = i + 1
436             Do While j <= Len(row) And Mid$(row, j, 1) = " "
437                 j = j + 1
            Loop
439             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
440             If isKey And token = key Then
441                 j = j + 1
442                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
443                     j = j + 1
                Loop
445                 If Mid$(row, j, 1) = Chr$(34) Then
446                     j = j + 1
447                     Do While j <= Len(row)
448                         c = Mid$(row, j, 1)
449                         If c = "\" Then
450                             j = j + 1
451                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
453                             Exit Do
                        Else
455                             JsonRowValue = JsonRowValue & c
                        End If
457                         j = j + 1
                    Loop
                End If
460                 Exit Function
            End If
        End If
463         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
471     Set fs = CreateObject("Scripting.FileSystemObject")
472     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
474     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
476         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
478             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
479                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
481                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
482                 depth = 0: inString = False
483                 For i = 1 To Len(text)
484                     c = Mid$(text, i, 1)
485                     If inString Then
486                         If c = "\" Then
487                             i = i + 1
                        ElseIf c = Chr$(34) Then
489                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
492                         inString = True
                    ElseIf c = "{" Then
494                         depth = depth + 1
495                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
497                         depth = depth - 1
498                         If depth = 0 Then
499                             row = Mid$(text, start, i - start + 1)
500                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
502                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
509     On Error GoTo 0
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
515     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
517         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
519     If found = 0 Then
520         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
521         Exit Sub
    End If
523     Do
524         changed = False
525         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
527             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
528                 parts = Split(DependencyIds(i), ",")
529                 For k = 0 To UBound(parts)
530                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
532                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
534                         skipBuilt.Remove dependency
535                         rebuilt = rebuilt & " " & dependency
536                         found = found - 1
537                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
543     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
544     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
548     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
553     currentIdentity = identity
554     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
556     If Len(resultRows) > 0 Then resultRows = resultRows & ","
557     resultRows = resultRows & row
558     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
559     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
564     needle = """status"":" & Quote(status) & ",""error"""
565     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub AttemptDesign(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean)
    ' One build of one recipe in its own new document: the recipe's operations, rebuild, equation and expect checks, and, when
    ' saveResult, the native and STEP/DXF files. Errors propagate to the caller. A probe that is not kept passes saveResult False.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, stepFile As String
573     identity = currentIdentity
574     matrixLogged = False
575     drivenCount = 0
576     Set widthDimension = Nothing
577     probeNote = ""
578     Set refs = CreateObject("Scripting.Dictionary")
579     Set components = CreateObject("Scripting.Dictionary")
580     Set stateChecks = New Collection
581     Set loadedDocs = New Collection
582     Set lastFeature = Nothing
583     If IsDrawing(index) Then
584         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
586         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
588         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
589         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
590         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
592         loadedDocs.Add model.GetTitle()
    Else
594         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
597     Set doc = app.NewDocument(template, 0, 0#, 0#)
598     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
600     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
602     attemptOldErrors = doc.ShowFeatureErrorDialog
603     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
605     doc.ShowFeatureErrorDialog = False
606     BuildDesign index
607     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
609         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
611     VerifyEquations
612     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
613     Set fs = CreateObject("Scripting.FileSystemObject")
614     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
615     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
616     attemptFiles = "[]"
617     If Not saveResult Then Exit Sub
618     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
620     SaveFile fs.BuildPath(folder, native)
621     If IsDrawing(index) Then
622         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
624         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
626         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
628         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
631     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
633         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
635         app.CloseDoc doc.GetTitle()
636         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
638         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
640     attemptFiles = "[" & Quote(native) & "," & Quote(stepFile) & "]"
End Sub

Private Function TryAttempt(ByVal index As Long, ByVal folder As String, ByVal saveResult As Boolean) As String
    ' AttemptDesign with the error trapped: "" on success, else the step, line and description of the failure.
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
646     On Error GoTo Failed
647     helixStartKnown = False
648     helixEndKnown = False
649     AttemptDesign index, folder, saveResult
650     Exit Function
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
653     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
654     TryAttempt = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
End Function

Private Sub ReleaseAttempt(ByVal folder As String)
    ' Close, unsaved, what one probe left open, so that the next candidate starts in a fresh document.
    Dim title As Variant
660     On Error GoTo Failed
661     If doc Is Nothing Then entityModeSaved = False
662     EndEntity
663     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
665         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": CloseDoc"
667         app.CloseDoc doc.GetTitle()
    End If
669     Set doc = Nothing
670     attemptErrorsSaved = False
671     If Not loadedDocs Is Nothing Then
672         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
674             app.CloseDoc CStr(title)
        Next title
    End If
677     Set loadedDocs = Nothing
678     Exit Sub
Failed:
680     AppendLog folder, currentIdentity, "release documents", Erl, Err.Number, Err.Description
681     Set doc = Nothing
682     Set loadedDocs = Nothing
683     attemptErrorsSaved = False
End Sub

Private Sub DeleteResultFiles(ByVal folder As String, ByVal identity As String)
    Dim fs As Object, extension As Variant
688     Set fs = CreateObject("Scripting.FileSystemObject")
689     For Each extension In Array(".sldprt", ".sldasm", ".slddrw", ".dxf", ".step")
    stepLabel = currentIdentity & ": FileExists"
691         If fs.FileExists(fs.BuildPath(folder, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(folder, identity & CStr(extension))
    Next extension
End Sub

Private Function ProbeEntry(ByVal itemLabel As String, ByVal passed As Boolean, ByVal errorText As String, ByVal noteText As String) As String
    ' One results.json probes entry inside the portal's limits: name 60, error 300 characters (note 300 too).
697     ProbeEntry = "{""name"":" & Quote(Left$(itemLabel, 60)) & ",""ok"":" & IIf(passed, "true", "false") & ",""error"":" & Quote(Left$(errorText, 300))
698     If Len(noteText) > 0 Then ProbeEntry = ProbeEntry & ",""note"":" & Quote(Left$(noteText, 300))
699     ProbeEntry = ProbeEntry & "}"
End Function

Private Sub RunProbes(ByVal index As Long, ByVal folder As String, ByVal started As Double, ByRef status As String, ByRef message As String, ByRef files As String)
    ' Probe mode: each candidate approach of the recipe is built in its own fresh document. The first that passes is saved (its files are
    ' the recipe's); the others are built only to record whether they pass. After the first success no probe starts once the recipe has
    ' used PROBE_SECONDS. probesJson / probeKept go into the recipe's results.json row.
    Dim count As Long, k As Long, itemName As String, failure As String, kept As Boolean, elapsed As Double, entry As String, summary As String
    Dim keptMitigations As Object, keptPrimary As Object, keptFallback As Object
708     count = CandidateCount(index)
709     probesJson = ""
710     probeKept = ""
711     status = "failed"
712     For k = 1 To count
713         itemName = CandidateName(index, k)
714         elapsed = Timer - started
715         If elapsed < 0 Then elapsed = elapsed + 86400#
716         If kept And elapsed > PROBE_SECONDS Then
717             failure = "skipped: the recipe had already used " & CStr(CLng(elapsed)) & " s (limit " & CStr(PROBE_SECONDS) & " s for probes after the first success)"
718             entry = ProbeEntry(itemName, False, failure, "")
719             AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": " & failure
        Else
721             probeCandidate = itemName
722             If k > 1 Then
                ' The mitigation counters of a recipe are the kept candidate's (or the last one's when none passes).
724                 Set mitigations = CreateObject("Scripting.Dictionary")
725                 Set primaryFailures = CreateObject("Scripting.Dictionary")
726                 Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
            End If
728             failure = TryAttempt(index, folder, Not kept)
729             ReleaseAttempt folder
730             probeCandidate = ""
731             If Len(failure) = 0 Then
732                 entry = ProbeEntry(itemName, True, "", probeNote)
733                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": ok"
734                 If Not kept Then
735                     kept = True
736                     probeKept = Left$(itemName, 60)
737                     files = attemptFiles
738                     Set keptMitigations = mitigations
739                     Set keptPrimary = primaryFailures
740                     Set keptFallback = fallbackSuccesses
                End If
            Else
743                 entry = ProbeEntry(itemName, False, failure, "")
744                 AppendLog folder, currentIdentity, "probe", 0, 0, "probe " & currentIdentity & " candidate " & CStr(k) & " " & itemName & ": failed " & failure
745                 If Len(summary) > 0 Then summary = summary & " | "
746                 summary = summary & itemName & ": " & failure
747                 If Not kept Then DeleteResultFiles folder, currentIdentity
            End If
        End If
750         If k <= 20 Then
751             If Len(probesJson) > 0 Then probesJson = probesJson & ","
752             probesJson = probesJson & entry
        End If
    Next k
755     If kept Then
756         status = "ok"
757         Set mitigations = keptMitigations
758         Set primaryFailures = keptPrimary
759         Set fallbackSuccesses = keptFallback
    Else
761         message = "Every candidate failed: " & summary
    End If
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
768     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
769     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
774     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
776     TryTopologySelect = topology.Select4(appendSelection, data)
777     Exit Function
Failed:
779     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
784     If swMajor < 34 And Not always Then Exit Sub
785     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
786     mitigations(itemName) = mitigations(itemName) + 1
787     If primaryFailed Then
788         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
789         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
790         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
796     For Each itemName In mitigations.Keys
797         If Len(entries) > 0 Then entries = entries & " "
798         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
799         If primaryFailures.Exists(itemName) Then
800             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
803     If Len(entries) = 0 Then entries = "none"
804     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
809     For Each itemName In mitigations.Keys
810         If Len(entries) > 0 Then entries = entries & ","
811         counts = "{""count"":" & CStr(mitigations(itemName))
812         If primaryFailures.Exists(itemName) Then
813             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
815         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
817     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
822     channel = FreeFile
823     Open folder & "\FixtureBuilder.log" For Append As #channel
824     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
827     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
832     Set fs = CreateObject("Scripting.FileSystemObject")
833     If Len(tried) > 0 Then tried = tried & "; "
834     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
836     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
843     Set fs = CreateObject("Scripting.FileSystemObject")
844     Select Case kind
        Case "part"
846             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
848             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
850             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
852     If Len(override) > 0 Then
853         candidate = TryTemplate(override, tried)
854         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
857     defaultTemplate = app.GetUserPreferenceStringValue(preference)
858     If Len(defaultTemplate) > 0 Then
859         candidate = TryTemplate(defaultTemplate, tried)
860         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
863     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
865     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
867     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
869     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
871     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
873     extension = fs.GetExtensionName(filename)
874     For Each folder In Split(folders, ";")
875         folder = Trim$(CStr(folder))
876         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
878             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
879             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
881             match = fs.BuildPath(folder, "*." & extension)
882             If Len(tried) > 0 Then tried = tried & "; "
883             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
885             If fs.FolderExists(folder) Then
886                 match = Dir$(match)
887                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
889                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
890                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
891                     match = Dir$()
                Loop
            End If
        End If
    Next folder
896     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
900     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
906     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
907     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
913     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
915     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
917     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
919     Set manager = doc.Extension.CustomPropertyManager("")
920     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
922         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
924         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
927     configs = doc.GetConfigurationNames()
928     If Not IsEmpty(configs) Then
929         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
931             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
932             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
934                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
936                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
944     text = Replace(text, "\", "\\")
945     text = Replace(text, Chr$(34), "\" & Chr$(34))
946     text = Replace(text, vbCr, "\r")
947     text = Replace(text, vbLf, "\n")
948     text = Replace(text, vbTab, "\t")
949     For code = 0 To 31
950         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
952     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
957     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
958     Set regex = CreateObject("VBScript.RegExp")
959     regex.Global = True
960     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
961     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
966     Set stream = CreateObject("ADODB.Stream")
967     stream.Type = 2
968     stream.Charset = "utf-8"
969     stream.Open
970     stream.WriteText text
971     stream.Position = 0
972     stream.Type = 1
973     stream.Position = 3
974     Set binaryStream = CreateObject("ADODB.Stream")
975     binaryStream.Type = 1
976     binaryStream.Open
977     stream.CopyTo binaryStream
978     binaryStream.SaveToFile path, 2
979     binaryStream.Close
980     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
984     If itemName = "last" Then
985         Set Ref = lastFeature
    Else
987         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
992     Require feature, "Feature API returned no feature"
993     Set lastFeature = feature
994     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
996     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
1000     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
1004     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1010     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
1012     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
1014     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
1017     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
1019     If TypeOf entity Is SldWorks.SketchSegment Then
1020         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1022         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1024         Set topology = entity
1025         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1029             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1030             selected = TryTopologySelect(topology, appendSelection, data)
1031             afterSelect = before
1032             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1034                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1035                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1036                 If Select4Grew(appendSelection, before, afterSelect) Then
1037                     RecordMitigation "select4-false-but-selected", True
1038                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1039                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1044             selected = topology.Select4(appendSelection, data)
        End If
1046         If Not selected Then
1047             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
1048             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
1050             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1051                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1053             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1061     If appendSelection Then
1062         Select4Grew = (after = before + 1)
    Else
1064         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1073     If Not appendSelection Then Exit Function
1074     RecordMitigation "multiselect2-append-count", True
1075     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1076     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1077     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1078     If after <> before + 1 Then Exit Function
1079     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1080     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
1086     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
1087     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
1088     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
1089     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
1096     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1098     bodies = PartDocument(doc).GetBodies2(0, False)
1099     If Not IsEmpty(bodies) Then
1100         For Each body In bodies
1101             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
1103                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
1106                 entities = body.GetEdges()
            End If
1108             If Not IsEmpty(entities) Then
1109                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1111                     closeFlag = entity.GetClosestPointOn(x, y, z)
1112                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
1113                     matches = False
1114                     If distance <= 0.0000001 ^ 2 Then
1115                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
1117                             normal = entity.Normal
1118                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
1121                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
1123                             tangent = curve.Evaluate2(closeFlag(3), 1)
1124                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
1125                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
1128                     If matches Then
1129                         count = count + 1
1130                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
1136     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1142     doc.ClearSelection2 True
1143     If Not face Is Nothing Then
1144         sketchPlane = "face"
1145         Pick face, False, 0
    Else
1147         sketchPlane = plane
1148         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1150         Set feature = doc.FirstFeature()
1151         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1153             If feature.GetTypeName2() = "RefPlane" Then
1154                 If count = wanted Then Exit Do
1155                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
1158             Set feature = feature.GetNextFeature()
        Loop
1160         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1162         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1163         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1165             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1166             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
1168             doc.ClearSelection2 True
1169             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1171             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1175     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1177     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1182     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1184     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1185     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1186     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1188     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1190     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1191     Require active, "Assembly activation failed"
1192     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1194     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1195     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1197     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1198     Set components(itemName) = component
1199     Ground component, grounded
1200     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1207     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1208     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1210         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1213         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1219     Set assemblyDoc = doc
1220     On Error GoTo Failed
1221     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1223     Set doc = component.GetModelDoc2()
1224     Require doc, "Component model is not loaded"
1225     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1226     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1228     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1229     Require ComponentGeom, "Component entity mapping failed"
1230     Exit Function
Failed:
1232     message = "(line " & CStr(Erl) & "): " & Err.Description
1233     Set doc = assemblyDoc
1234     Err.Raise 5, , message
End Function

Private Function ProbeMateEntity(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' Round 9 probe candidates for the distance part of an insert mate: the edge itself (candidates edge-*), or the planar face bounded by
    ' the circular edge whose normal is along the circleData's axis (candidates face-*), mapped into the assembly.
    Dim assemblyDoc As Object, component As Object, edge As Object, faces As Variant, face As Object, circleData As Variant, normal As Variant
    Dim i As Long, dotValue As Double, circleLength As Double, normalLength As Double, message As String
1242     If Left$(probeCandidate, 4) <> "face" Then
1243         Set ProbeMateEntity = ComponentGeom(componentName, kind, x, y, z, nx, ny, nz)
1244         Exit Function
    End If
1246     Set assemblyDoc = doc
1247     On Error GoTo Failed
1248     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1250     Set doc = component.GetModelDoc2()
1251     Require doc, "Component model is not loaded"
1252     Set edge = Geom(kind, x, y, z, nx, ny, nz)
1253     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": CircleParams"
1255     circleData = edge.GetCurve().CircleParams
    stepLabel = currentIdentity & ": GetTwoAdjacentFaces2"
1257     faces = edge.GetTwoAdjacentFaces2()
1258     circleLength = Sqr(circleData(3) * circleData(3) + circleData(4) * circleData(4) + circleData(5) * circleData(5))
1259     For i = LBound(faces) To UBound(faces)
1260         Set face = faces(i)
    stepLabel = currentIdentity & ": Normal"
1262         normal = face.Normal
1263         normalLength = Sqr(normal(0) * normal(0) + normal(1) * normal(1) + normal(2) * normal(2))
    stepLabel = currentIdentity & ": IsPlane"
1265         If face.GetSurface().IsPlane() And circleLength > 0 And normalLength > 0 Then
1266             dotValue = Abs(circleData(3) * normal(0) + circleData(4) * normal(1) + circleData(5) * normal(2)) / (circleLength * normalLength)
1267             If dotValue >= 0.999999 Then
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1269                 Set ProbeMateEntity = component.GetCorrespondingEntity(face)
1270                 Exit For
            End If
        End If
    Next i
1274     If ProbeMateEntity Is Nothing Then Err.Raise 5, , "No planar face with a normal along the circleData axis is bounded by the edge at " & NumberList(Array(x, y, z)) & " m of " & componentName
1275     Exit Function
Failed:
1277     message = "(line " & CStr(Erl) & "): " & Err.Description
1278     Set doc = assemblyDoc
1279     Err.Raise 5, , message
End Function

Private Function ProbeMateAlign() As Long
    ' swMateAlign_e Aligned 0, AntiAligned 1, Closest 2: the candidate names Align 1 or Align 2; outside probe mode Align 1.
1284     ProbeMateAlign = IIf(InStr(probeCandidate, "align2") > 0, 2, 1)
End Function

Private Function ProbeMateFlip() As Boolean
1288     ProbeMateFlip = (Right$(probeCandidate, 4) = "flip")
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1294     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1295     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1299         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1301         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1302         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1303         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1304         upper = 0#
1305         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1307         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1308         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1311     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1312     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1322     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1324     bodies = PartDocument(doc).GetBodies2(0, False)
1325     If Not IsEmpty(bodies) Then
1326         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1328             entities = body.GetFaces()
1329             If Not IsEmpty(entities) Then
1330                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1332                     closeFlag = entity.GetClosestPointOn(x, y, z)
1333                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1335                         Set surface = entity.GetSurface()
1336                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1338                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1340                                 params = surface.CylinderParams
1341                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1342                                 If length > 0 Then
1343                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1344                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1345                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1346                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1347                                     If size > 0.000000001 Then
1348                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1349                                             count = count + 1
1350                                             Set CylinderFace = entity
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
1361     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1366     Set assemblyDoc = doc
1367     On Error GoTo Failed
1368     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1370     Set doc = component.GetModelDoc2()
1371     Require doc, "Component model is not loaded"
1372     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1373     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1375     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1376     Require ComponentCylinderGeom, "Component entity mapping failed"
1377     Exit Function
Failed:
1379     message = "(line " & CStr(Erl) & "): " & Err.Description
1380     Set doc = assemblyDoc
1381     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1390     box = component.GetBox(False, False)
1391     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1392     If nx <> 0 Then
1393         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1395         index = 1: sign = ny: plane = py
    Else
1397         index = 2: sign = nz: plane = pz
    End If
1399     a = sign * (box(index) - plane)
1400     b = sign * (box(index + 3) - plane)
1401     low = a: high = b
1402     If b < a Then
1403         low = b: high = a
    End If
1405     centre = (low + high) / 2
1406     If wantOutside Then
1407         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1409         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1411     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1418     Set surface = entity.GetSurface()
1419     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1421     params = surface.CylinderParams
1422     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1423     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1428     For Each item In values
1429         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1435     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1437     For Each key In components.Keys
1438         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1440         map(CStr(key)) = CStr(component.Name2)
    Next key
1442     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1453     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1454         RecordMitigation "showconfiguration-already-active", False, True
1455         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1458     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1460     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1461     If nowActive = configName Then
1462         If Not shown Then
1463             RecordMitigation "showconfiguration-false-but-active", True, True
1464             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1466         Exit Sub
    End If
1468     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1477     Set configManager = doc.ConfigurationManager
1478     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1480     existing = doc.GetConfigurationNames()
1481     If Not IsEmpty(existing) Then
1482         For Each item In existing
1483             If Len(names) > 0 Then names = names & ", "
1484             names = names & CStr(item)
1485             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1489     Set config = configManager.ActiveConfiguration
1490     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1492     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1495     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1496     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1498     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1500     If config.Name <> configName Then
1501         RecordMitigation "configuration-activate-after-add", True, True
1502         ActivateConfiguration doc, configName, "the new configuration"
1503         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1505     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1508         instance = CStr(components(CStr(item)).Name2)
1509         statuses = ""
1510         For attempt = 0 To 1
1511             If attempt = 1 Then
1512                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1514                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1517             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1519             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1520             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1521             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1523             status = component.SetSuppression2(0)
1524             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1525             If status = swSuppressionChangeOk Then
1526                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1527                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1528                 Exit For
            End If
        Next attempt
1531         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1533     wanted = master
1534     If requestedActive <> "master" Then wanted = configName
1535     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1537     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1539     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1540     Set entry = CreateObject("Scripting.Dictionary")
1541     entry("kind") = "configuration"
1542     entry("master") = master
1543     entry("name") = configName
1544     entry("active") = wanted
1545     entry("targets") = targets
1546     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1548     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1556     Set configManager = doc.ConfigurationManager
1557     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1559     Set config = configManager.ActiveConfiguration
1560     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1562     states = config.GetDisplayStates()
1563     If Not IsEmpty(states) Then
1564         For Each item In states
1565             If Len(names) > 0 Then names = names & ", "
1566             names = names & CStr(item)
1567             defaultState = CStr(item)
1568             count = count + 1
        Next item
    End If
1571     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1572     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1574     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1576     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1577     For Each item In targets
1578         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1580         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1582         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1584             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1586             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1588             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1589             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1592     wanted = defaultState
1593     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1595     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1596     Set entry = CreateObject("Scripting.Dictionary")
1597     entry("kind") = "display_state"
1598     entry("default") = defaultState
1599     entry("name") = stateName
1600     entry("active") = wanted
1601     entry("targets") = targets
1602     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1604     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1609     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1611     everyComponent = AssemblyDocument(model).GetComponents(True)
1612     If Not IsEmpty(everyComponent) Then
1613         For Each item In everyComponent
1614             Set component = item
    stepLabel = currentIdentity & ": Name2"
1616             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1619     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1627     existing = model.GetConfigurationNames()
1628     For Each item In existing
1629         If Len(names) > 0 Then names = names & ", "
1630         names = names & CStr(item)
1631         count = count + 1
1632         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1634     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1636     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1638     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1640     active = config.Name
1641     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1642     Set instanceMap = entry("components")
1643     For Each item In existing
1644         ActivateConfiguration model, CStr(item), "saved configuration"
1645         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1647         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1649             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1650             Set component = parts(CStr(instanceMap(label)))
1651             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1653             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1656     ActivateConfiguration model, active, "saved configuration (reactivating)"
1657     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1662     Set parts = SavedComponents(model)
1663     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1665     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1667         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1668         Set component = parts(CStr(instanceMap(label)))
1669         expected = swComponentVisible
1670         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1672         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1680     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1682     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1684     states = config.GetDisplayStates()
1685     For Each item In states
1686         If Len(names) > 0 Then names = names & ", "
1687         names = names & CStr(item)
1688         count = count + 1
1689         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1691     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1693     CheckVisibility model, entry, CStr(entry("active"))
1694     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1696         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1697         CheckVisibility model, entry, CStr(item)
    Next item
1699     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1706     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1707     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1708     Require model, "The saved assembly could not be reopened to read its states back"
1709     On Error GoTo Failed
1710     For Each entry In stateChecks
1711         If Len(report) > 0 Then report = report & "; "
1712         If CStr(entry("kind")) = "configuration" Then
1713             report = report & ReadBackConfiguration(model, entry)
        Else
1715             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1719     app.CloseDoc model.GetTitle()
1720     CheckSavedStates = "saved file read back: " & report
1721     Exit Function
Failed:
1723     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1725     app.CloseDoc model.GetTitle()
1726     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1731     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1733     Set feature = doc.FirstFeature()
1734     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1736         If feature.GetTypeName2() = "RefPlane" Then
1737             If count = wanted Then Exit Do
1738             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1741         Set feature = feature.GetNextFeature()
    Loop
1743     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1745     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1747     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1748     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1750         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1751         Require feature, "Reference plane failed"
1752         Set feature = NewestFeature()
    End If
1754     Require feature, "Reference plane failed"
1755     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1761     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1763     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1765     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1766     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1768     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1770     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1772     doc.ClearSelection2 True
1773     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1775     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1776     Set WorldAxis = NewestFeature()
1777     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1783     Set vertex = edge.GetStartVertex()
1784     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1786     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1788     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1789     For i = 0 To 1
1790         Set vertex = vertices(i)
1791         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1793         point = vertex.GetPoint()
1794         If PointDistance(point, startPoint) <= 0.0000001 Then
1795             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1797             radii(i) = endRadius
        Else
1799             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1802     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1803     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1807     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1813     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1814     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1816     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1821     ReDim result(LBound(values) To UBound(values))
1822     For i = LBound(values) To UBound(values)
1823         result(i) = CDbl(values(i))
    Next i
1825     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1830     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1832     Set point = app.GetMathUtility().CreatePoint(coordinates)
1833     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1835     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1837     Set point = point.MultiplyTransform(sketchTransform)
1838     Require point, "Math point transform failed"
1839     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1842         values = point.ArrayData
1843         RecordMitigation "arraydata-copy-always"
1844         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1845             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1847             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1851         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1862     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1863     matrix = TransformValues(sketchTransform)
1864     If Not MatrixUsable(matrix) Then Exit Function
1865     localValues = MatrixPoint(matrix, x, y, z)
1866     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1867     RecordMitigation "localpoint-arraydata-mismatch"
1868     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1871     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1880     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1881     If planar Then
1882         mapped = PlaneMap(x, y, z)
1883         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1884             RecoverLocalPoint = mapped
1885             Exit Function
        End If
    End If
1888     RecordMitigation "localpoint-zero-detected"
1889     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1890     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1891     If Not matrixLogged Then
1892         If IsArray(matrix) Then
1893             note = note & " matrix=" & NumberList(matrix)
        Else
1895             note = note & " matrix=unavailable"
        End If
1897         matrixLogged = True
    End If
1899     If MatrixUsable(matrix) Then
1900         localValues = MatrixPoint(matrix, x, y, z)
1901         If planar Then
1902             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1903                 RecordMitigation "localpoint-matrix-mismatch"
1904                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1905                 localValues = Empty
            End If
        End If
1908         If IsArray(localValues) Then
1909             RecordMitigation "localpoint-matrix"
1910             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1911             RecoverLocalPoint = localValues
1912             Exit Function
        End If
    End If
1915     If planar Then
1916         RecordMitigation "localpoint-planemap"
1917         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1918         RecoverLocalPoint = mapped
1919         Exit Function
    End If
1921     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1922     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1928     On Error GoTo Failed
1929     TransformValues = sketchTransform.ArrayData
1930     Exit Function
Failed:
1932     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1938     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1948     If Not IsArray(matrix) Then Exit Function
1949     first = LBound(matrix)
1950     If UBound(matrix) - first < 12 Then Exit Function
1951     For i = 0 To 12
1952         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1954     For i = 0 To 2
1955         For j = 0 To 2
1956             dot = 0#
1957             For k = 0 To 2
1958                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1960             expected = 0#
1961             If i = j Then expected = 1#
1962             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1965     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1971     first = LBound(matrix)
1972     scaleFactor = CDbl(matrix(first + 12))
1973     For j = 0 To 2
1974         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1976     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1981     For i = LBound(values) To UBound(values)
1982         If i > LBound(values) Then text = text & ","
1983         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1985     NumberList = text
End Function

Private Sub BeginEntity()
1989     If swMajor < 34 Then Exit Sub
1990     oldAddToDB = doc.SketchManager.AddToDB
1991     entityModeSaved = True
1992     doc.SketchManager.AddToDB = True
1993     RecordMitigation "addtodb-always"
1994     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1998     If Not entityModeSaved Then Exit Sub
1999     doc.SketchManager.AddToDB = oldAddToDB
2000     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2006     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
2008     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
2010     Set display = doc.AddDimension2(x, y, z)
2011     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
2013     Set value = display.GetDimension2(0)
2014     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
2016     value.SystemValue = size
2017     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
2024     Set equations = doc.GetEquationMgr()
2025     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
2027     index = equations.Add2(equations.GetCount(), text, True)
2028     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
2034     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
2036     text = """" & target.FullName & """ = " & rightSide
2037     AddEquation text
2038     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
2039     Set drivenDimensions(drivenCount) = target
2040     drivenExpected(drivenCount) = expected
2041     drivenLabels(drivenCount) = label & ": " & text
2042     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
2047     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
2049         measured = drivenDimensions(i).SystemValue
2050         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2058     Set feature = doc.FeatureByPositionReverse(0)
2059     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
2061         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
2063     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
2069     Set feature = doc.FirstFeature()
2070     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
2072         If feature.GetTypeName2() = wanted Then
2073             Set FindFeature = feature
2074             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
2077         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
2083     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
2084     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
2090     bodies = SolidBodies()
2091     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2093         properties = body.GetMassProperties(1#)
2094         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
2096     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredCenter() As Variant
    ' mm, Array(x, y, z). Volume-weighted centre of mass of all solid bodies: IBody2.GetMassProperties indexes 0-2 are the centre (m), 3 the volume.
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double, weighted(2) As Double, i As Long
2102     bodies = SolidBodies()
2103     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
2105         properties = body.GetMassProperties(1#)
2106         total = total + CDbl(properties(LBound(properties) + 3))
2107         For i = 0 To 2
2108             weighted(i) = weighted(i) + CDbl(properties(LBound(properties) + i)) * CDbl(properties(LBound(properties) + 3))
        Next i
    Next body
2111     If total <= 0 Then Err.Raise 5, , "No volume to take a centre of mass of"
2112     MeasuredCenter = Array(weighted(0) / total * 1000#, weighted(1) / total * 1000#, weighted(2) / total * 1000#)
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
2119     direction(axisIndex) = side
2120     bodies = SolidBodies()
2121     first = True
2122     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
2124         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
2125         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
2130         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
2131         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
2137     measured = MeasuredVolume()
2138     tolerance = 0.0001 * Abs(expected)
2139     If tolerance < 0.05 Then tolerance = 0.05
2140     checkReport = checkReport & " volume=" & NumberList(Array(measured))
2141     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
2146     measured = MeasuredExtreme(axisIndex, side)
2147     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
2148     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
2149     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
2154     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
2155     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
2156     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
2161     Set feature = FindFeature("SheetMetal")
2162     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
2164     Set sheetData = feature.GetDefinition()
2165     Require sheetData, "Sheet-Metal feature data unavailable"
2166     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
2171             Set allowance = sheetData.GetCustomBendAllowance()
2172             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
2174             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
2176             measured = allowance.KFactor
    End Select
2178     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
2179     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
2183     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
2184     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
2190     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
2192         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
2193         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
2195         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2197         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2202     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
2203     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
2213     baseRoute = ""
2214     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
2215     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2216     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2218     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
2219     If Not feature Is Nothing Then
2220         baseRoute = "insert"
2221         Set BaseFlangeFeature = feature
2222         Exit Function
    End If
2224     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
2228     RecordMitigation "baseflange-doc-example", True, True
2229     PrepareBaseFlange profileFeature, kFactor, False
2230     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
2232     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
2233     If Not feature Is Nothing Then
2234         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
2236         Set sheet = FindFeature("SheetMetal")
2237         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
2239         Set sheetData = sheet.GetDefinition()
2240         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2242         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2244         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2246         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2248         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2250         sheetData.ReleaseSelectionAccess
2251         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2252         baseRoute = "insert"
2253         Set BaseFlangeFeature = feature
2254         Exit Function
    End If
2256     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2258     RecordMitigation "baseflange-featuredata", True, True
2259     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2260     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2262     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2263     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2265     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2267     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2270     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2272         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2274         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2277         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2280     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2282     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2284     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2286     Set feature = doc.FeatureManager.CreateFeature(baseData)
2287     If Not feature Is Nothing Then
2288         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2289         baseRoute = "featuredata"
2290         Set BaseFlangeFeature = feature
2291         Exit Function
    End If
2293     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2294     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2300     Set flange = FindFeature("SMBaseFlange")
2301     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2303     Set baseFlangeData = flange.GetDefinition()
2304     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2306     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2307     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2309         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2311         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2314         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2316         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2319     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2321     baseFlangeData.ReleaseSelectionAccess
2322     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2323     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2328     near = MeasuredExtreme(axisIndex, -side)
2329     far = MeasuredExtreme(axisIndex, side)
2330     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2331         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2333         BaseFlangeSide = "wrong"
    Else
2335         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2340     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2345     doc.EditUndo2 1
2346     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2355     Set profileFeature = lastFeature
2356     Require profileFeature, "Base flange profileFeature sketch missing"
2357     origin = planeOffset * 1000#
2358     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2360     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2361     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2362     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2363     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2365         RecordMitigation "baseflange-thicken-reverse", True, True
2366         BaseFlangeUndo
2367         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2368         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2369         If verdict = "ok" Then
2370             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2372             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2375             RecordMitigation "baseflange-reverse-direction", True, True
2376             BaseFlangeUndo
2377             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2378             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2379             If verdict = "ok" Then
2380                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2382                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2385                 RecordMitigation "baseflange-modify-reverse", True, True
2386                 BaseFlangeUndo
2387                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2388                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2389                 For Each member In Array("ReverseThickness", "ReverseDirection")
2390                     If verdict = "ok" Then Exit For
2391                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2392                     FlipBuiltBaseFlange CStr(member), tried
2393                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2394                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2395                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2396                         FlipBuiltBaseFlange CStr(member), tried
2397                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2400                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2401                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2405     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2406     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2415     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2417     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2418     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2420     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2422     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2424     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2426     Set profileSketch = doc.SketchManager.ActiveSketch
2427     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2429     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2430     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2431     If IsArray(spanStart) Then
2432         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2433         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2434         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2438         doc.ClearSelection2 True
2439         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2441         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2443         segments = profileSketch.GetSketchSegments()
2444         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2445         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2447         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2449         Set endPoint = profileLine.GetEndPoint2()
2450         Require startPoint, "Converted flange edge has no start point"
2451         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2453         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2455         pb = Array(endPoint.X, endPoint.Y, 0#)
2456         count = 4
    End If
2458     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2459     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2460     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2461     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2462     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2463     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2464     For i = 0 To count - 2
2465         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2466         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2468         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2469         EndEntity
2470         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2473     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2475     doc.SketchManager.InsertSketch True
2476     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2480     Set flangeEdges(0) = edge
2481     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2482     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2490     ReDim edges(count - 1)
2491     ReDim sketches(count - 1)
2492     For i = 0 To count - 1
2493         Set edges(i) = flangeEdges(i)
2494         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2497     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2498     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2499     edgeList = edges
2500     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2502     result = flangeData.AddEdges(edgeList, sketchList)
2503     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2505     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2507     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2509     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2511     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2513     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2515     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2517     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2519     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2521     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2523     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2524     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2526         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2528         flangeData.UseReliefRatio = (reliefMode = 1)
2529         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2531             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2534             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2536             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2540     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2541     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)) & " flange=" & probeCandidate, "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2543     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2544     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2546     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2547     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2548         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2550     Set FlangeFeature = feature
End Function

Private Sub CheckCornerSize(ByVal cornerItem As Object, ByVal index As Long, ByVal reliefType As Long, ByVal sizeValue As Double)
    ' Round 10 (field, 34.4.0): a corner keeps only the one slot dimension its relief type uses (round SlotWidth, square SlotLength, tear none).
    Dim kept As Double, memberName As String
2556     If reliefType = swCornerCircularRelief Then
2557         memberName = "SlotWidth"
    stepLabel = currentIdentity & ": SlotWidth"
2559         kept = cornerItem.SlotWidth
    ElseIf reliefType = swCornerSquareRelief Then
2561         memberName = "SlotLength"
    stepLabel = currentIdentity & ": SlotLength"
2563         kept = cornerItem.SlotLength
    Else
2565         Exit Sub
    End If
2567     If Abs(kept - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept " & memberName & "=" & NumberList(Array(kept)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
End Sub

Private Function MultiEdgeLength(ByVal height As Double, ByVal thickness As Double, ByVal forOffset As Boolean) As Double
    ' Round 10: the several-edge flange came out one thickness too tall (22 mm for 20). The probe candidates vary which of the profile sketch
    ' height and IEdgeFlangeFeatureData.OffsetDistance is reduced by the sheet thickness.
    Dim lengthMode As String
2574     lengthMode = probeCandidate
2575     If Len(lengthMode) = 0 Then lengthMode = "length-less-thickness"
2576     MultiEdgeLength = height
2577     If lengthMode = "length-less-thickness" Then MultiEdgeLength = height - thickness
2578     If lengthMode = "profile-less-thickness" And Not forOffset Then MultiEdgeLength = height - thickness
2579     If lengthMode = "offset-less-thickness" And forOffset Then MultiEdgeLength = height - thickness
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2589     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2591     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2593     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2594     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2596     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2598     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2599     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2603         RecordMitigation "corner-relief-body-scope", True, True
2604         bodyList = SolidBodies()
2605         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2606         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2608         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2610         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2611         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2612         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2613         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2615         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2616         If reliefError = swCornerReliefError_InvalidBody Then
2617             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2619             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2620             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2622             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2624         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2626     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2627     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2628     For index = LBound(corners) To UBound(corners)
2629         Set cornerItem = corners(index)
2630         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2632             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotWidth"
2634             If reliefType = swCornerCircularRelief Then cornerItem.SlotWidth = sizeValue
    stepLabel = currentIdentity & ": SlotLength"
2636             If reliefType = swCornerSquareRelief Then cornerItem.SlotLength = sizeValue
        End If
    Next index
    ' Round 10: the read-back is the size on the collected corner objects (GetCornerAtIndex returns swCornerReliefError_IndexNotAvailable there),
    ' and only the one dimension the relief type keeps.
2641     For index = LBound(corners) To UBound(corners)
2642         Set cornerItem = corners(index)
2643         CheckCornerSize cornerItem, index - LBound(corners), reliefType, sizeValue
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2646     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2647     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2648     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as " & IIf(reliefType = swCornerCircularRelief, "SlotWidth", IIf(reliefType = swCornerSquareRelief, "SlotLength", "nothing")) & " of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "the one slot dimension this relief type keeps") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2658     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2660     b = edge.GetEndVertex().GetPoint()
2661     length = PointDistance(a, b)
2662     If kind = "width" Then
2663         If PointDistance(corner, b) < 0.000000001 Then
2664             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2666             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2668         startAt = firstValue: endAt = firstValue + secondValue
    Else
2670         k = 0
2671         For i = 1 To 2
2672             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2674         If b(k) < a(k) Then
2675             swap = a: a = b: b = swap
        End If
2677         startAt = firstValue: endAt = length - secondValue
    End If
2679     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2680     For i = 0 To 2
2681         unit(i) = (b(i) - a(i)) / length
2682         startPoint(i) = a(i) + unit(i) * startAt
2683         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2685     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2692     first = LBound(matrix)
2693     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2694     length = Sqr(du * du + dv * dv)
2695     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2696     nu = -dv / length: nv = du / length
2697     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2698     If component * side < 0 Then
2699         nu = -nu: nv = -nv: component = -component
    End If
2701     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2702     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long, ByVal thickness As Double) As Object
    ' Point, lengths and thickness in metres. Round 9 probe candidates: Reverse False / True, each on the edge the recipe names or on the
    ' edge at the other face of the flange top (one sheet thickness away along the hem axis). The first one is also the one used outside
    ' probe mode. The + extreme along the hem axis rises by thickness plus gap on either side (field, S04a/b/g: 60 -> 63 for both Reverse
    ' values) and is information only. Round 10: the verdict is the added material's centroid (from the centre of mass and volume before
    ' and after) against the flange mid-plane, which is one half sheet thickness below the + extreme.
    Dim feature As Object, reverseSide As Boolean, before As Double, after As Double, candidate As String, target(2) As Double, noteText As String
    Dim comBefore As Variant, comAfter As Variant, volumeBefore As Double, volumeAfter As Double, added As Double, centroid As Double, middle As Double, delta As Double
2713     candidate = probeCandidate
2714     If Len(candidate) = 0 Then candidate = "reverse-false"
2715     reverseSide = (Right$(candidate, 12) = "reverse-true")
2716     before = MeasuredExtreme(hemAxis, 1)
2717     volumeBefore = MeasuredVolume(): comBefore = MeasuredCenter()
2718     target(0) = x: target(1) = y: target(2) = z
2719     If Left$(candidate, 15) = "edge-other-face" Then
2720         If Abs(target(hemAxis) - before / 1000#) < 0.000000001 Then target(hemAxis) = target(hemAxis) - thickness Else target(hemAxis) = target(hemAxis) + thickness
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
2723     doc.ClearSelection2 True
2724     Pick Geom("edge", target(0), target(1), target(2), dx, dy, dz), False, 0
2725     callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap)) & " edge(m)=" & NumberList(Array(target(0), target(1), target(2))) & " candidate=" & candidate
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2727     Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2728     If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2730     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2731     after = MeasuredExtreme(hemAxis, 1)
2732     volumeAfter = MeasuredVolume(): comAfter = MeasuredCenter()
2733     added = volumeAfter - volumeBefore
2734     noteText = Mid$("XYZ", hemAxis + 1, 1) & "+ extreme " & Replace(Format$(before, "0.0000"), ",", ".") & " -> " & Replace(Format$(after, "0.0000"), ",", ".") & " mm, recipe side " & IIf(hemSide > 0, "+", "-") & "; COM " & NumberList(Array(comBefore(0), comBefore(1), comBefore(2))) & " -> " & NumberList(Array(comAfter(0), comAfter(1), comAfter(2))) & " mm, added volume " & NumberList(Array(added)) & " mm3"
2735     If added < 0.001 Then
2736         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2737         Err.Raise 5, , "The hem added no material (" & noteText & "): " & callInputs
    End If
2739     centroid = (volumeAfter * comAfter(hemAxis) - volumeBefore * comBefore(hemAxis)) / added
2740     middle = before - thickness * 1000# / 2#
2741     delta = centroid - middle
2742     noteText = noteText & "; added material centroid " & Mid$("XYZ", hemAxis + 1, 1) & "=" & Replace(Format$(centroid, "0.0000"), ",", ".") & " vs flange mid-plane " & Replace(Format$(middle, "0.0000"), ",", ".")
2743     AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem side: " & noteText & "; " & callInputs
2744     If delta * hemSide <= 0.001 Then Err.Raise 5, , "Hem folded to the wrong side of the flange (" & noteText & "): " & callInputs
2745     probeNote = noteText
2746     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2751     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2752     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2753         RecordMitigation "hem-edge-at-flange-top", False, True
2754         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2759     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2769     matrix = view.ModelToViewTransform.ArrayData
2770     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2771     first = LBound(matrix)
2772     For i = 0 To 5
2773         ones = 0
2774         zeros = 0
2775         For j = 0 To 2
2776             If i < 3 Then
2777                 value = CDbl(matrix(first + 3 * i + j))
            Else
2779                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2781             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2782             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2784         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2786     For i = 0 To 2
2787         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2794     first = LBound(matrix)
2795     For j = 0 To 2
2796         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2798     For i = 0 To 2
2799         For j = 0 To 2
2800             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2803     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2807     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2815     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2820     For i = 0 To 2
2821         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2823     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2829     stored = record(key)
2830     If convert = 0 Then
2831         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2833         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2844     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2846     matrix = view.ModelToViewTransform.ArrayData
2847     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2849     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2850     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2851     Set found = New Collection
2852     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2854         Set curve = entity.GetCurve()
2855         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2857             If curve.IsLine() Then
2858                 Set record = CreateObject("Scripting.Dictionary")
2859                 record("kind") = "line"
2860                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2862                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2864                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2866                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2869                 parameters = curve.CircleParams
2870                 Set record = CreateObject("Scripting.Dictionary")
2871                 record("kind") = "circle"
2872                 Set record("entity") = entity
2873                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2875                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2880     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2881     chosen = -1
2882     For convert = 0 To 1
2883         ok = True
2884         For Each record In found
2885             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2886             If record("kind") = "line" Then
2887                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2890         If ok Then
2891             chosen = convert
2892             Exit For
        End If
    Next convert
2895     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2896     spaceName = IIf(chosen = 0, "model", "view")
2897     For Each record In found
2898         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2899         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2901     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2907     For Each record In records
2908         If record("kind") = "line" Then
2909             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2910                 Set PlanSingle = record
2911                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2920     For Each record In records
2921         If record("kind") = "circle" Then
2922             If NearFlat(record("a"), point) Then
2923                 Set PlanReference = record
2924                 Exit Function
            End If
        End If
    Next record
2928     For Each record In records
2929         If record("kind") = "line" Then
2930             a = record("a")
2931             b = record("b")
2932             runX = b(0) - a(0)
2933             runY = b(1) - a(1)
2934             size = Sqr(runX * runX + runY * runY)
2935             If size > 0.000000001 Then
2936                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2937                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2938                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2939                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2940                         Set PlanReference = record
2941                         Exit Function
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
2953     dx = second(0) - first(0)
2954     dy = second(1) - first(1)
2955     length = Sqr(dx * dx + dy * dy)
2956     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2957     Set lineRecord = PlanSingle(records, first, second)
2958     If Not lineRecord Is Nothing Then
2959         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2961         DimensionPlan.Add lineRecord
2962         Exit Function
    End If
2964     Set one = PlanReference(records, first, dx / length, dy / length)
2965     Set two = PlanReference(records, second, dx / length, dy / length)
2966     If one Is Nothing Or two Is Nothing Then Exit Function
2967     If one Is two Then Exit Function
2968     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2970     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2972     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2976     On Error GoTo Failed
2977     Pick entity, appendSelection, 0
2978     TryPick = True
2979     Exit Function
Failed:
2981     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2988     doc.ClearSelection2 True
2989     If source Is Nothing Then
2990         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2992         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2995         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2997         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2999         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
3001     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3003     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
3005     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
3006         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
3008         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
3010         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
3012         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
3013         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
3015     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3021     For Each record In plan
3022         If Len(kinds) > 0 Then kinds = kinds & "+"
3023         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
3026     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
3028     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3030     doc.ClearSelection2 True
3031     Set pickView = view
3032     i = 0
3033     For Each record In plan
3034         If Not TryPick(record("entity"), i > 0) Then
3035             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
3037             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3038             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3040         i = i + 1
    Next record
3042     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3044     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
3046     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
3048     Set display = doc.AddDimension2(textX, textY, 0#)
3049     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
3051     Set dimensionValue = display.GetDimension2(0)
3052     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
3054     measured = dimensionValue.SystemValue / 0.001
3055     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
3057     doc.ClearSelection2 True
3058     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3064     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
3066     Set view = drawingInterface.GetFirstView()
3067     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
3069         Set display = view.GetFirstDisplayDimension5()
3070         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
3072             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3073             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
3075             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
3077             If seen.Exists(key) Then
3078                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
3081                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
3084             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
3087         Set view = view.GetNextView()
    Loop
3089     For i = LBound(expected) To UBound(expected)
3090         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
3092         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3093         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
3095             seen.Remove key
        Else
3097             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
3101     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3102     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
3113     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
3115     Set sheetObject = drawingInterface.GetCurrentSheet()
3116     Require sheetObject, "The new drawing has no current sheet"
3117     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
3119     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
3120     labels = Array("base", "vertical", "beside")
3121     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
3122     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
3123     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
3124     For k = 0 To 2
3125         Set activeView = views(k)
3126         axes(k) = ViewDrop(activeView)
3127         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
3129         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
3131     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
3132     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
3133     ReDim expected(UBound(dims))
3134     For index = 0 To UBound(dims)
3135         dimensionItem = dims(index)
3136         expected(index) = CDbl(dimensionItem(0))
3137         chosenView = -1
3138         For k = 0 To 2
3139             If Not cacheDone(k) Then
3140                 Set activeView = views(k)
3141                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
3142                 cacheDone(k) = True
            End If
3144             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
3145             If Not plan Is Nothing Then
3146                 chosenView = k
3147                 Exit For
            End If
        Next k
3150         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
3151         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
3153         outline = activeView.GetOutline()
3154         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
3155         text = ""
    stepLabel = currentIdentity & ": Count"
3157         For k = 0 To plan.Count - 1
3158             If k > 0 Then text = text & " + "
3159             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
3162         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
3164     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3171     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3173     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3174     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
3176     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3177     If Err.Number = 0 Then SaveFile path
3178     failureNumber = Err.Number
3179     failure = Err.Description
3180     failingStep = stepLabel
3181     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
3183     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3184     stepLabel = failingStep
3185     On Error GoTo 0
3186     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3187     stepLabel = currentIdentity & ": DXF file check"
3188     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
3190     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
3192     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
3194     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
3199     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
3200     Set BreakCornerFeature = NewestFeature()
3201     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3203     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
3209     Set FoldedFlatPattern = FindFeature("FlatPattern")
3210     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
3212     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
3213     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
3214     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
3226     along = distance: across = distance * Tan(angle)
3227     If wantFlipped Then
3228         wanted = across: other = along
    Else
3230         wanted = along: other = across
    End If
3232     flipBit = wantFlipped
3233     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
3235         doc.ClearSelection2 True
3236         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
3237         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3239         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
3240         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
3241         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
3243         closeFlag = face.GetClosestPointOn(ex, ey, ez)
3244         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
3245         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
3246         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
3247         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
3249         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3251         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
3253         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
3254         flipBit = Not flipBit
    Next attempt
3256     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
3257     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
3264     RecordMitigation "fillet3-variable-doc-example", True, True
3265     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3267     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
3269         doc.ClearSelection2 True
3270         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
3273     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
3274     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3285     RecordMitigation "fillet-variable-featuredata", True, True
3286     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3287     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3288     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3290     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3292     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3293     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3295     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3296     Set edgeArray(0) = edge
3297     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3299     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3301     count = filletData.FilletItemsCount
3302     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3304         RecordMitigation "fillet-variable-access-selections", True, True
3305         firstCount = count
3306         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3307         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3309         accessed = filletData.AccessSelections(doc, Nothing)
3310         failureNumber = Err.Number
3311         failure = Err.Description
3312         Err.Clear
3313         On Error GoTo 0
3314         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3318             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3319             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3321         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3323         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3325         count = filletData.FilletItemsCount
3326         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3328             If accessed Then filletData.ReleaseSelectionAccess
3329             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3331         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3334     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3336     Set ends(1) = edge.GetEndVertex()
3337     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3339         Set filletItem = filletData.GetFilletItemAtIndex(index)
3340         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3341         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3343         point = filletItem.GetPoint()
3344         failure = Err.Description
3345         If Err.Number <> 0 Then point = Empty
3346         Err.Clear
3347         On Error GoTo 0
3348         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3349         matched = -1
3350         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3352             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3354         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3355         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3356         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3358         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3361     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3363     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3364     If VariableFilletFeatureData Is Nothing Then
3365         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3367         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
3372     If value Then
3373         YesNo = "True"
    Else
3375         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3384     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3386     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3388     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3389     If selected Or after = before + 1 Then
3390         If Not selected Then
3391             RecordMitigation "feature-select2-false-but-selected", True, True
3392             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3394         Exit Sub
    End If
3396     If Len(byNameType) > 0 Then
3397         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3399         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3401         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3402             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3403             Exit Sub
        End If
    End If
3406     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3412     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3413     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3415         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3417         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3419         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3420         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3421         If grew = 1 Then
3422             If i > 0 Then
3423                 RecordMitigation "start-point-select-type", True, True
3424                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3426             SelectStartPoint = CStr(kinds(i))
3427             Exit Function
        End If
    Next i
3430     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3436     If candidate Is Nothing Then
3437         Set made = NewestFeature()
    Else
3439         Set made = candidate
    End If
3441     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3443     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3445     shown = made.Name
3446     For Each piece In Split(LCase$(wanted), "|")
3447         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3449     If shown = beforeName Or Not found Then
3450         stepLabel = currentIdentity & ": " & apiName
3451         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3453     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3458     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3460     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3464     If returned Then Exit Sub
3465     RecordMitigation "variable-helix-call-returned-false", False, True
3466     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3474     Set helixData = helix.GetDefinition()
3475     If helixData Is Nothing Then
3476         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3477         Exit Sub
    End If
3479     pitchCount = "n/a"
3480     If wantVariable Then
3481         pitchCount = "unreadable"
3482         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3484         pitchCount = CStr(helixData.PitchCount)
3485         If Err.Number <> 0 Then pitchCount = "unreadable"
3486         Err.Clear
3487         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3490     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3492     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3497     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3498     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3500         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3502     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3504         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3506     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3508         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3510     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3511     If wantVariable And IsNumeric(pitchCount) Then
3512         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3514     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3521     doc.ClearSelection2 True
3522     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3523     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3525     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3526     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3527     HelixReadBack made, expected, label, False, 0
3528     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 10 candidates: HeightAndPitch with each region's
    ' cumulative height (the mean pitch of a region times its revolutions), or PitchAndRevolution with its revolutions; the sketch
    ' selected by Select2 or by name.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long, byHeight As Boolean
    Dim total As Double, argument As Double
3537     chosen = probeCandidate
3538     If Left$(chosen, 17) = "modify-definition" Then
3539         Set BuildVariableHelix = ModifiedHelix(sketchFeature, reverse, clockwise, startAngle, regions, label, chosen)
3540         Exit Function
    End If
3542     If Not IsVariableCandidate(chosen) Then chosen = "height-pitch-cumulative-height"
3543     byHeight = (Left$(chosen, 12) = "height-pitch")
3544     If byHeight Then defined = swHelixDefinedBy_HeightAndPitch Else defined = swHelixDefinedBy_PitchAndRevolution
    stepLabel = currentIdentity & ": ClearSelection2"
3546     doc.ClearSelection2 True
3547     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3548     beforeName = NewestName()
3549     If IsVariableCandidate(probeCandidate) Then probeNote = chosen & ": Helixdef " & CStr(defined) & ", region argument " & IIf(byHeight, "cumulative height", "revolutions")
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3551     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3553     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3554     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3555         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3556         If byHeight Then argument = total Else argument = regions(3 * i)
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3558         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(argument, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3561     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3562     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3563     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3564     Set BuildVariableHelix = made
End Function

Private Function ModifiedHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String, ByVal chosen As String) As Object
    ' Round 11: a constant helix (InsertHelix), then IHelixFeatureData.VariablePitch = True and the regions set by SetRegionParameterAtIndex
    ' (Revolution, Pitch, Diameter; the -height candidate sets Height, the cumulative height, instead of Revolution), InsertRecord /
    ' AddLastRecord for a missing record, IFeature.ModifyDefinition. regions = Array(revolutions, pitch, diameter, ...) per region, metres.
    Dim beforeName As String, made As Object, helixData As Object, shown As Object, i As Long, count As Long, regionCount As Long, byHeight As Boolean
    Dim total As Double, notes As String, status As Long, added As Boolean, modified As Boolean, heights() As Double, lastRevolutions As Double
3573     regionCount = (UBound(regions) + 1) \ 3
3574     lastRevolutions = regions(3 * (regionCount - 1))
3575     byHeight = (Right$(chosen, 7) = "-height")
3576     ReDim heights(regionCount - 1)
3577     For i = 1 To regionCount - 1
3578         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3579         heights(i) = total
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
3582     doc.ClearSelection2 True
3583     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3584     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3586     doc.InsertHelix reverse, clockwise, False, False, swHelixDefinedBy_PitchAndRevolution, regions(1) * lastRevolutions, regions(1), lastRevolutions, 0#, startAngle
3587     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
    stepLabel = currentIdentity & ": GetDefinition"
3589     Set helixData = made.GetDefinition()
3590     Require helixData, "The helix definition is unavailable (IFeature.GetDefinition returned nothing)"
    stepLabel = currentIdentity & ": VariablePitch"
3592     helixData.VariablePitch = True
    stepLabel = currentIdentity & ": PitchCount"
3594     notes = "PitchCount after VariablePitch=True is " & CStr(helixData.PitchCount)
3595     For i = 0 To regionCount - 1
    stepLabel = currentIdentity & ": PitchCount"
3597         If i >= helixData.PitchCount Then
    stepLabel = currentIdentity & ": InsertRecord"
3599             added = helixData.InsertRecord(i)
3600             If added Then
3601                 notes = notes & "; record " & CStr(i) & " added by InsertRecord"
            Else
    stepLabel = currentIdentity & ": AddLastRecord"
3604                 added = helixData.AddLastRecord(Array(regions(3 * i), regions(3 * i + 1), heights(i), regions(3 * i + 2)))
3605                 notes = notes & "; record " & CStr(i) & " added by AddLastRecord: " & YesNo(added)
            End If
        End If
3608         If byHeight Then
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3610             status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Height, heights(i))
        Else
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3613             status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Revolution, regions(3 * i))
        End If
3615         If status <> 0 Then notes = notes & "; SetRegionParameterAtIndex(" & CStr(i) & ", region parameter) returned " & CStr(status)
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3617         status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Pitch, regions(3 * i + 1))
3618         If status <> 0 Then notes = notes & "; SetRegionParameterAtIndex(" & CStr(i) & ", pitch) returned " & CStr(status)
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3620         status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Diameter, regions(3 * i + 2))
3621         If status <> 0 Then notes = notes & "; SetRegionParameterAtIndex(" & CStr(i) & ", diameter) returned " & CStr(status)
    Next i
    stepLabel = currentIdentity & ": ModifyDefinition"
3624     modified = made.ModifyDefinition(helixData, doc, Nothing)
3625     notes = notes & "; ModifyDefinition returned " & YesNo(modified)
3626     probeNote = chosen & ": " & notes
3627     AppendLog currentFolder, currentIdentity, "helix", 0, 0, chosen & ": " & notes
    stepLabel = currentIdentity & ": GetDefinition"
3629     Set shown = made.GetDefinition()
3630     Require shown, "The helix definition is unavailable after ModifyDefinition"
    stepLabel = currentIdentity & ": PitchCount"
3632     count = shown.PitchCount
3633     On Error Resume Next
3634     For i = 0 To count - 1
    stepLabel = currentIdentity & ": GetRegionParameterAtIndex"
3636         AppendLog currentFolder, currentIdentity, "helix region", 0, 0, "region " & CStr(i) & ": revolution " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Revolution))) & _
            ", pitch " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Pitch) * 1000#)) & " mm, height " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Height) * 1000#)) & _
            " mm, diameter " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Diameter) * 1000#)) & " mm"
3639         Err.Clear
    Next i
3641     On Error GoTo 0
3642     HelixReadBack made, Array(-1#, -1#, -1#), label, True, regionCount
3643     Set ModifiedHelix = made
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3648     IsVariableCandidate = (itemName = "modify-definition-revolution" Or itemName = "modify-definition-height" Or itemName = "height-pitch-cumulative-height" Or itemName = "revolution-pitch-revolutions")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3657     Set reference = curveFeature.GetSpecificFeature2()
3658     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3660     Set firstEdge = reference.GetFirstSegment()
3661     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3663     Set curveObject = firstEdge.GetCurve()
3664     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3666     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3668     values = curveObject.Evaluate2(startParameter, 1)
3669     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3670     first = LBound(values)
3671     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3672     For i = 0 To 2
3673         helixStart(i) = CDbl(values(first + i))
3674         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3676     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3677     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3678     For i = 0 To 2
3679         helixTangent(i) = helixTangent(i) / length
    Next i
3681     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3688     Set reference = curveFeature.GetSpecificFeature2()
3689     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3691     Set edge = reference.GetFirstSegment()
3692     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
3693     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
3695         count = reference.GetSegmentCount()
3696         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
3698             Set edge = reference.GetNextSegment()
3699             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
3702     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
3709     helixEndKnown = False
3710     On Error GoTo Unavailable
3711     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
3713     Set curveObject = lastEdge.GetCurve()
3714     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3716     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3718     values = curveObject.Evaluate2(endParameter, 1)
3719     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
3720     first = LBound(values)
3721     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
3722     For i = 0 To 2
3723         helixEnd(i) = CDbl(values(first + i))
3724         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
3726     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
3727     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
3728     For i = 0 To 2
3729         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
3731     helixEndKnown = True
3732     Exit Sub
Unavailable:
3734     helixEndKnown = False
3735     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
3742     Set edge = CurveEdge(curveFeature, wantEnd)
3743     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
3745         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
3748         Set vertex = edge.GetStartVertex()
    End If
3750     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3752     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3754     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3756     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3758     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3760     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
3761     If wantEnd Then
3762         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
3764         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
3772     If IsPlaneCandidate(probeCandidate) And InStr(probeCandidate, "+") > 0 Then mode = Mid$(probeCandidate, InStr(probeCandidate, "+") + 1)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3774     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3775     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3777         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3779         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
3780         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3783         Set reference = curveFeature.GetSpecificFeature2()
3784         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
3786         count = reference.GetSegmentCount()
3787         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
3789         Set edge = reference.GetFirstSegment()
3790         For i = 1 To count
3791             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3793             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3795             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3797             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
3799             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3802         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
3803         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
3805         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
3810     IsPlaneCandidate = (itemName = "edge-start-vertex" Or itemName = "edge-start-vertex+path-segments" Or itemName = "edge-start-vertex+path-by-name" Or itemName = "curve-start-vertex" Or itemName = "edge-end-vertex" Or itemName = "origin-on-curve")
End Function

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3817     doc.SketchManager.Insert3DSketch True
3818     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
3819     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
3821     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
3822     EndEntity
3823     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3825     doc.SketchManager.Insert3DSketch True
3826     Set sketchFeature = NewestFeature()
3827     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3829     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3831     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3833     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
3835     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
3843     CurveStart curveFeature
3844     note = ""
3845     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
3846     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
3848     CurveEnd curveFeature
3849     chosen = probeCandidate
3850     If InStr(chosen, "+") > 0 Then chosen = Left$(chosen, InStr(chosen, "+") - 1)
3851     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
3853     doc.ClearSelection2 True
3854     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3855     first = swRefPlaneReferenceConstraint_Perpendicular
3856     second = swRefPlaneReferenceConstraint_Coincident
3857     If chosen = "origin-on-curve" Then
3858         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
3859         second = 0
3860         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
3862         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
3864         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
3866         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
3868     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
3869     If IsPlaneCandidate(probeCandidate) Then probeNote = probeCandidate & ": " & how
3870     summary = SelectionSummary()
3871     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3873     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
3874     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3875     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
3880     If helixStartKnown Then
3881         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
3883         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long
3891     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
3893     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
3894     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
3895     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
3896     first = LBound(matrix)
3897     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
3898     If dotValue > 1# Then dotValue = 1#
3899     If dotValue < 0.000000000001 Then
3900         angle = 1.5707963267949
    Else
3902         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
3904     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
3906     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
3909         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
3910         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
3911         If dotValue > 1# Then dotValue = 1#
3912         If dotValue < 0.000000000001 Then
3913             farAngle = 1.5707963267949
        Else
3915             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
3917         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
3919         If Abs(CDbl(farValues(2))) <= 0.000001 Then
3920             RecordMitigation "profile-plane-through-curve-end", True, True
3921             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
3922             For i = 0 To 2
3923                 helixStart(i) = helixEnd(i)
3924                 helixTangent(i) = helixEndTangent(i)
            Next i
3926             localValues = farValues
3927             angle = farAngle
3928             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
3931     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
3932     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3938     doc.ClearSelection2 True
3939     sketchPlane = "on_plane"
3940     Require planeFeature, "Profile plane was not built"
3941     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3943     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3945     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3950     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3951     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3952     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3959     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3961     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3963     Set centrePoint = circleSegment.GetCenterPoint2()
3964     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3966     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3968     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3970     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3972     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3974     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3975     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3977     doc.SketchAddConstraints "sgATPIERCE"
3978     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3979     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3981     doc.ClearSelection2 True
3982     Exit Sub
Skipped:
3984     reason = Err.Description
3985     On Error Resume Next
3986     RecordMitigation "pierce-relation-skipped", True, True
3987     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3988     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3990     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3994     Select Case index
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
4106     Select Case index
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
4218     Select Case index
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
4230     Select Case index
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
4342     checkFailures = ""
4343     checkReport = ""
4344     Select Case index
        Case 0
4346             ExpectVolume 6000.0#
4347             ExpectBound 0, -1, -10.0#
4348             ExpectBound 1, -1, -15.0#
4349             ExpectBound 2, -1, 0.0#
4350             ExpectBound 0, 1, 10.0#
4351             ExpectBound 1, 1, 15.0#
4352             ExpectBound 2, 1, 10.0#
        Case 1
4354             ExpectVolume 7200.0#
4355             ExpectBound 0, -1, -10.0#
4356             ExpectBound 1, -1, -15.0#
4357             ExpectBound 2, -1, 0.0#
4358             ExpectBound 0, 1, 10.0#
4359             ExpectBound 1, 1, 15.0#
4360             ExpectBound 2, 1, 12.0#
        Case 2
4362             ExpectVolume 62831.85#
4363             ExpectBound 0, -1, -30.0#
4364             ExpectBound 1, -1, -30.0#
4365             ExpectBound 2, -1, 0.0#
4366             ExpectBound 0, 1, 30.0#
4367             ExpectBound 1, 1, 30.0#
4368             ExpectBound 2, 1, 40.0#
        Case 3
4370             ExpectVolume 47123.89#
4371             ExpectBound 2, -1, 0.0#
4372             ExpectBound 2, 1, 40.0#
        Case 4
4374             ExpectVolume 5803.65#
4375             ExpectBound 0, -1, -10.0#
4376             ExpectBound 1, -1, -15.0#
4377             ExpectBound 2, -1, 0.0#
4378             ExpectBound 0, 1, 10.0#
4379             ExpectBound 1, 1, 15.0#
4380             ExpectBound 2, 1, 10.0#
        Case 5
4382             ExpectVolume 5671.7#
4383             ExpectBound 0, -1, -10.0#
4384             ExpectBound 1, -1, -15.0#
4385             ExpectBound 2, -1, 0.0#
4386             ExpectBound 0, 1, 10.0#
4387             ExpectBound 1, 1, 15.0#
4388             ExpectBound 2, 1, 10.0#
        Case 6
4390             ExpectVolume 5991.42#
4391             ExpectBound 0, -1, -10.0#
4392             ExpectBound 1, -1, -15.0#
4393             ExpectBound 2, -1, 0.0#
4394             ExpectBound 0, 1, 10.0#
4395             ExpectBound 1, 1, 15.0#
4396             ExpectBound 2, 1, 10.0#
        Case 7
4398             ExpectVolume 5980.69#
4399             ExpectBound 0, -1, -10.0#
4400             ExpectBound 1, -1, -15.0#
4401             ExpectBound 2, -1, 0.0#
4402             ExpectBound 0, 1, 10.0#
4403             ExpectBound 1, 1, 15.0#
4404             ExpectBound 2, 1, 10.0#
        Case 8
4406             ExpectVolume 5982.83#
4407             ExpectBound 0, -1, -10.0#
4408             ExpectBound 1, -1, -15.0#
4409             ExpectBound 2, -1, 0.0#
4410             ExpectBound 0, 1, 10.0#
4411             ExpectBound 1, 1, 15.0#
4412             ExpectBound 2, 1, 10.0#
        Case 9
4414             ExpectBound 0, -1, -10.0#
4415             ExpectBound 1, -1, -15.0#
4416             ExpectBound 2, -1, 0.0#
4417             ExpectBound 0, 1, 10.0#
4418             ExpectBound 1, 1, 15.0#
4419             ExpectBound 2, 1, 10.0#
        Case 10
4421             ExpectBound 0, -1, -10.0#
4422             ExpectBound 1, -1, -15.0#
4423             ExpectBound 2, -1, 0.0#
4424             ExpectBound 0, 1, 10.0#
4425             ExpectBound 1, 1, 15.0#
4426             ExpectBound 2, 1, 10.0#
        Case 11
4428             ExpectVolume 5990.0#
4429             ExpectBound 0, -1, -10.0#
4430             ExpectBound 1, -1, -15.0#
4431             ExpectBound 2, -1, 0.0#
4432             ExpectBound 0, 1, 10.0#
4433             ExpectBound 1, 1, 15.0#
4434             ExpectBound 2, 1, 10.0#
        Case 12
4436             ExpectVolume 5977.5#
4437             ExpectBound 0, -1, -10.0#
4438             ExpectBound 1, -1, -15.0#
4439             ExpectBound 2, -1, 0.0#
4440             ExpectBound 0, 1, 10.0#
4441             ExpectBound 1, 1, 15.0#
4442             ExpectBound 2, 1, 10.0#
        Case 13
4444             ExpectVolume 5980.0#
4445             ExpectBound 0, -1, -10.0#
4446             ExpectBound 1, -1, -15.0#
4447             ExpectBound 2, -1, 0.0#
4448             ExpectBound 0, 1, 10.0#
4449             ExpectBound 1, 1, 15.0#
4450             ExpectBound 2, 1, 10.0#
        Case 14
4452             ExpectVolume 5980.0#
4453             ExpectBound 0, -1, -10.0#
4454             ExpectBound 1, -1, -15.0#
4455             ExpectBound 2, -1, 0.0#
4456             ExpectBound 0, 1, 10.0#
4457             ExpectBound 1, 1, 15.0#
4458             ExpectBound 2, 1, 10.0#
        Case 15
4460             ExpectVolume 5976.91#
4461             ExpectBound 0, -1, -10.0#
4462             ExpectBound 1, -1, -15.0#
4463             ExpectBound 2, -1, 0.0#
4464             ExpectBound 0, 1, 10.0#
4465             ExpectBound 1, 1, 15.0#
4466             ExpectBound 2, 1, 10.0#
        Case 16
4468             ExpectVolume 5976.91#
4469             ExpectBound 0, -1, -10.0#
4470             ExpectBound 1, -1, -15.0#
4471             ExpectBound 2, -1, 0.0#
4472             ExpectBound 0, 1, 10.0#
4473             ExpectBound 1, 1, 15.0#
4474             ExpectBound 2, 1, 10.0#
        Case 17
4476             ExpectVolume 2098.5#
4477             ExpectBound 0, -1, -10.0#
4478             ExpectBound 1, -1, -15.0#
4479             ExpectBound 2, -1, 0.0#
4480             ExpectBound 0, 1, 10.0#
4481             ExpectBound 1, 1, 15.0#
4482             ExpectBound 2, 1, 10.0#
        Case 18
4484             ExpectVolume 2672.0#
4485             ExpectBound 0, -1, -10.0#
4486             ExpectBound 1, -1, -15.0#
4487             ExpectBound 2, -1, 0.0#
4488             ExpectBound 0, 1, 10.0#
4489             ExpectBound 1, 1, 15.0#
4490             ExpectBound 2, 1, 10.0#
        Case 19
4492             ExpectVolume 11623.01#
4493             ExpectBound 0, -1, 0.0#
4494             ExpectBound 1, -1, 0.0#
4495             ExpectBound 2, -1, 0.0#
4496             ExpectBound 0, 1, 60.0#
4497             ExpectBound 1, 1, 40.0#
4498             ExpectBound 2, 1, 5.0#
        Case 20
4500             ExpectVolume 11497.35#
4501             ExpectBound 0, -1, 0.0#
4502             ExpectBound 1, -1, 0.0#
4503             ExpectBound 2, -1, 0.0#
4504             ExpectBound 0, 1, 60.0#
4505             ExpectBound 1, 1, 40.0#
4506             ExpectBound 2, 1, 5.0#
        Case 21
4508             ExpectVolume 13288.94#
4509             ExpectBound 0, -1, -30.0#
4510             ExpectBound 1, -1, -30.0#
4511             ExpectBound 2, -1, 0.0#
4512             ExpectBound 0, 1, 30.0#
4513             ExpectBound 1, 1, 30.0#
4514             ExpectBound 2, 1, 5.0#
        Case 22
4516             ExpectVolume 13006.19#
4517             ExpectBound 0, -1, -30.0#
4518             ExpectBound 1, -1, -30.0#
4519             ExpectBound 2, -1, 0.0#
4520             ExpectBound 0, 1, 30.0#
4521             ExpectBound 1, 1, 30.0#
4522             ExpectBound 2, 1, 5.0#
        Case 23
4524             ExpectVolume 6250.0#
4525             ExpectBound 0, -1, -10.0#
4526             ExpectBound 1, -1, -20.0#
4527             ExpectBound 2, -1, 0.0#
4528             ExpectBound 0, 1, 10.0#
4529             ExpectBound 1, 1, 20.0#
4530             ExpectBound 2, 1, 10.0#
        Case 24
4532             ExpectVolume 6300.0#
4533             ExpectBound 0, -1, -10.0#
4534             ExpectBound 1, -1, -20.0#
4535             ExpectBound 2, -1, 0.0#
4536             ExpectBound 0, 1, 10.0#
4537             ExpectBound 1, 1, 20.0#
4538             ExpectBound 2, 1, 10.0#
        Case 25
4540             ExpectVolume 825.71#
        Case 26
4542             ExpectVolume 1290.17#
        Case 27
4544             ExpectBound 0, -1, -10.0#
4545             ExpectBound 1, -1, -10.0#
4546             ExpectBound 2, -1, 0.0#
4547             ExpectBound 0, 1, 10.0#
4548             ExpectBound 1, 1, 10.0#
4549             ExpectBound 2, 1, 30.0#
        Case 28
4551             ExpectBound 0, -1, -10.0#
4552             ExpectBound 1, -1, -10.0#
4553             ExpectBound 2, -1, 0.0#
4554             ExpectBound 0, 1, 10.0#
4555             ExpectBound 1, 1, 10.0#
4556             ExpectBound 2, 1, 40.0#
        Case 29
4558             ExpectVolume 6000.0#
4559             ExpectSize 0, 20.0#
4560             ExpectSize 1, 30.0#
4561             ExpectSize 2, 10.0#
        Case 30
4563             ExpectVolume 9375.0#
4564             ExpectSize 0, 25.0#
4565             ExpectSize 1, 30.0#
4566             ExpectSize 2, 12.5#
        Case 31
4568             ExpectVolume 392.7#
4569             ExpectBound 0, -1, -5.0#
4570             ExpectBound 1, -1, -5.0#
4571             ExpectBound 2, -1, 15.0#
4572             ExpectBound 0, 1, 5.0#
4573             ExpectBound 1, 1, 5.0#
4574             ExpectBound 2, 1, 20.0#
        Case 32
4576             ExpectVolume 392.7#
4577             ExpectBound 0, -1, -5.0#
4578             ExpectBound 1, -1, -5.0#
4579             ExpectBound 2, -1, 20.0#
4580             ExpectBound 0, 1, 5.0#
4581             ExpectBound 1, 1, 5.0#
4582             ExpectBound 2, 1, 25.0#
        Case 33
4584             ExpectVolume 299.43#
        Case 34
4586             ExpectVolume 318.09#
        Case 35
4588             ExpectVolume 6000.0#
4589             ExpectBound 0, -1, -10.0#
4590             ExpectBound 1, -1, -15.0#
4591             ExpectBound 2, -1, 0.0#
4592             ExpectBound 0, 1, 10.0#
4593             ExpectBound 1, 1, 15.0#
4594             ExpectBound 2, 1, 10.0#
        Case 36
4596             ExpectVolume 6000.0#
4597             ExpectBound 0, -1, -10.0#
4598             ExpectBound 1, -1, -15.0#
4599             ExpectBound 2, -1, 0.0#
4600             ExpectBound 0, 1, 10.0#
4601             ExpectBound 1, 1, 15.0#
4602             ExpectBound 2, 1, 10.0#
        Case 37
4604             ExpectVolume 392.7#
4605             ExpectSize 0, 5.0#
4606             ExpectSize 1, 5.0#
4607             ExpectSize 2, 20.0#
        Case 38
4609             ExpectVolume 12000.0#
4610             ExpectBound 0, -1, 0.0#
4611             ExpectBound 1, -1, 0.0#
4612             ExpectBound 2, -1, 0.0#
4613             ExpectBound 0, 1, 100.0#
4614             ExpectBound 1, 1, 60.0#
4615             ExpectBound 2, 1, 2.0#
4616             ExpectSheet "bend_radius", 1.0#
4617             ExpectSheet "k_factor", 0.44#
4618             ExpectSheet "thickness", 2.0#
        Case 39
4620             ExpectVolume 15000.0#
4621             ExpectBound 0, -1, 0.0#
4622             ExpectBound 1, -1, 0.0#
4623             ExpectBound 2, -1, 0.0#
4624             ExpectBound 0, 1, 100.0#
4625             ExpectBound 1, 1, 60.0#
4626             ExpectBound 2, 1, 2.5#
4627             ExpectSheet "bend_radius", 1.0#
4628             ExpectSheet "k_factor", 0.44#
4629             ExpectSheet "thickness", 2.5#
        Case 40
4631             ExpectVolume 15428.32#
4632             ExpectBound 0, -1, 0.0#
4633             ExpectBound 1, -1, 0.0#
4634             ExpectBound 2, -1, 0.0#
4635             ExpectBound 0, 1, 100.0#
4636             ExpectBound 2, 1, 20.0#
4637             ExpectSheet "bend_radius", 1.0#
4638             ExpectSheet "k_factor", 0.44#
4639             ExpectSheet "thickness", 2.0#
        Case 41
4641             ExpectVolume 16428.32#
4642             ExpectBound 0, -1, 0.0#
4643             ExpectBound 1, -1, 0.0#
4644             ExpectBound 2, -1, 0.0#
4645             ExpectBound 0, 1, 100.0#
4646             ExpectBound 2, 1, 25.0#
4647             ExpectSheet "bend_radius", 1.0#
4648             ExpectSheet "k_factor", 0.44#
4649             ExpectSheet "thickness", 2.0#
        Case 42
4651             ExpectSheet "bend_radius", 1.0#
4652             ExpectSheet "k_factor", 0.44#
4653             ExpectSheet "thickness", 2.0#
        Case 43
4655             ExpectSheet "bend_radius", 1.0#
4656             ExpectSheet "k_factor", 0.44#
4657             ExpectSheet "thickness", 2.0#
        Case 44
4659             ExpectSheet "bend_radius", 1.0#
4660             ExpectSheet "k_factor", 0.44#
4661             ExpectSheet "thickness", 2.0#
        Case 45
4663             ExpectBound 0, -1, 0.0#
4664             ExpectBound 1, -1, 0.0#
4665             ExpectBound 2, -1, 0.0#
4666             ExpectBound 0, 1, 100.0#
4667             ExpectBound 2, 1, 20.0#
4668             ExpectSheet "bend_radius", 1.0#
4669             ExpectSheet "k_factor", 0.44#
4670             ExpectSheet "thickness", 2.0#
        Case 46
4672             ExpectBound 0, -1, 0.0#
4673             ExpectBound 1, -1, 0.0#
4674             ExpectBound 2, -1, 0.0#
4675             ExpectBound 0, 1, 100.0#
4676             ExpectBound 2, 1, 20.0#
4677             ExpectSheet "bend_radius", 1.0#
4678             ExpectSheet "k_factor", 0.44#
4679             ExpectSheet "thickness", 2.0#
        Case 47
4681             ExpectVolume 15428.32#
4682             ExpectBound 0, -1, 0.0#
4683             ExpectBound 1, -1, 0.0#
4684             ExpectBound 2, -1, 0.0#
4685             ExpectBound 0, 1, 100.0#
4686             ExpectBound 2, 1, 20.0#
4687             ExpectSheet "bend_radius", 1.0#
4688             ExpectSheet "k_factor", 0.44#
4689             ExpectSheet "thickness", 2.0#
        Case 49
4691             ExpectBound 0, -1, 0.0#
4692             ExpectBound 1, -1, 0.0#
4693             ExpectBound 2, -1, 0.0#
4694             ExpectBound 2, 1, 20.0#
4695             ExpectSheet "bend_radius", 1.0#
4696             ExpectSheet "k_factor", 0.44#
4697             ExpectSheet "thickness", 2.0#
        Case 50
4699             ExpectBound 0, -1, 0.0#
4700             ExpectBound 1, -1, 0.0#
4701             ExpectBound 2, -1, 0.0#
4702             ExpectBound 2, 1, 20.0#
4703             ExpectSheet "bend_radius", 1.0#
4704             ExpectSheet "k_factor", 0.44#
4705             ExpectSheet "thickness", 2.0#
        Case 51
4707             ExpectBound 0, -1, 0.0#
4708             ExpectBound 1, -1, 0.0#
4709             ExpectBound 2, -1, 0.0#
4710             ExpectBound 2, 1, 20.0#
4711             ExpectSheet "bend_radius", 1.0#
4712             ExpectSheet "k_factor", 0.44#
4713             ExpectSheet "thickness", 2.0#
        Case 52
4715             ExpectBound 0, -1, 0.0#
4716             ExpectBound 1, -1, 0.0#
4717             ExpectBound 2, -1, 0.0#
4718             ExpectBound 2, 1, 20.0#
4719             ExpectSheet "bend_radius", 1.0#
4720             ExpectSheet "k_factor", 0.44#
4721             ExpectSheet "thickness", 2.0#
        Case 53
4723             ExpectBound 0, -1, 0.0#
4724             ExpectBound 1, -1, 0.0#
4725             ExpectBound 2, -1, 0.0#
4726             ExpectBound 2, 1, 20.0#
4727             ExpectSheet "bend_radius", 1.0#
4728             ExpectSheet "k_factor", 0.44#
4729             ExpectSheet "thickness", 2.0#
        Case 54
4731             ExpectBound 0, -1, 0.0#
4732             ExpectBound 1, -1, 0.0#
4733             ExpectBound 2, -1, 0.0#
4734             ExpectBound 2, 1, 20.0#
4735             ExpectSheet "bend_radius", 1.0#
4736             ExpectSheet "k_factor", 0.44#
4737             ExpectSheet "thickness", 2.0#
        Case 55
4739             ExpectVolume 16970.8#
4740             ExpectSheet "bend_radius", 1.0#
4741             ExpectSheet "k_factor", 0.44#
4742             ExpectSheet "thickness", 2.0#
        Case 56
4744             ExpectVolume 17027.88#
4745             ExpectSheet "bend_radius", 1.0#
4746             ExpectSheet "k_factor", 0.44#
4747             ExpectSheet "thickness", 2.0#
        Case 60
4749             ExpectVolume 16970.8#
4750             ExpectSheet "bend_radius", 1.0#
4751             ExpectSheet "k_factor", 0.44#
4752             ExpectSheet "thickness", 2.0#
        Case 61
4754             ExpectSheet "bend_radius", 1.0#
4755             ExpectSheet "k_factor", 0.44#
4756             ExpectSheet "thickness", 2.0#
        Case 62
4758             ExpectBound 0, -1, 0.0#
4759             ExpectBound 1, -1, 0.0#
4760             ExpectBound 2, -1, 0.0#
4761             ExpectBound 2, 1, 20.0#
4762             ExpectSheet "bend_radius", 1.0#
4763             ExpectSheet "k_factor", 0.44#
4764             ExpectSheet "thickness", 2.0#
        Case 63
4766             ExpectVolume 15428.32#
4767             ExpectSheet "bend_radius", 1.0#
4768             ExpectSheet "k_factor", 0.44#
4769             ExpectSheet "thickness", 2.0#
        Case 64
4771             ExpectVolume 15428.32#
4772             ExpectSheet "bend_radius", 1.0#
4773             ExpectSheet "k_factor", 0.44#
4774             ExpectSheet "thickness", 2.0#
        Case 65
4776             ExpectVolume 15428.32#
4777             ExpectSheet "bend_radius", 1.0#
4778             ExpectSheet "k_factor", 0.44#
4779             ExpectSheet "thickness", 2.0#
        Case 66
4781             ExpectVolume 15428.32#
4782             ExpectSheet "bend_radius", 1.0#
4783             ExpectSheet "k_factor", 0.44#
4784             ExpectSheet "thickness", 2.0#
        Case 67
4786             ExpectVolume 11996.14#
4787             ExpectBound 0, -1, 0.0#
4788             ExpectBound 1, -1, 0.0#
4789             ExpectBound 2, -1, 0.0#
4790             ExpectBound 0, 1, 100.0#
4791             ExpectBound 1, 1, 60.0#
4792             ExpectBound 2, 1, 2.0#
4793             ExpectSheet "bend_radius", 1.0#
4794             ExpectSheet "k_factor", 0.44#
4795             ExpectSheet "thickness", 2.0#
        Case 68
4797             ExpectVolume 11989.27#
4798             ExpectBound 0, -1, 0.0#
4799             ExpectBound 1, -1, 0.0#
4800             ExpectBound 2, -1, 0.0#
4801             ExpectBound 0, 1, 100.0#
4802             ExpectBound 1, 1, 60.0#
4803             ExpectBound 2, 1, 2.0#
4804             ExpectSheet "bend_radius", 1.0#
4805             ExpectSheet "k_factor", 0.44#
4806             ExpectSheet "thickness", 2.0#
        Case 69
4808             ExpectVolume 11984.55#
4809             ExpectBound 0, -1, 0.0#
4810             ExpectBound 1, -1, 0.0#
4811             ExpectBound 2, -1, 0.0#
4812             ExpectBound 0, 1, 100.0#
4813             ExpectBound 1, 1, 60.0#
4814             ExpectBound 2, 1, 2.0#
4815             ExpectSheet "bend_radius", 1.0#
4816             ExpectSheet "k_factor", 0.44#
4817             ExpectSheet "thickness", 2.0#
        Case 70
4819             ExpectVolume 11943.45#
4820             ExpectBound 0, -1, 0.0#
4821             ExpectBound 1, -1, 0.0#
4822             ExpectBound 2, -1, 0.0#
4823             ExpectBound 0, 1, 100.0#
4824             ExpectBound 1, 1, 60.0#
4825             ExpectBound 2, 1, 2.0#
4826             ExpectSheet "bend_radius", 1.0#
4827             ExpectSheet "k_factor", 0.44#
4828             ExpectSheet "thickness", 2.0#
        Case 71
4830             ExpectVolume 11830.35#
4831             ExpectBound 0, -1, 0.0#
4832             ExpectBound 1, -1, 0.0#
4833             ExpectBound 2, -1, 0.0#
4834             ExpectBound 0, 1, 100.0#
4835             ExpectBound 1, 1, 60.0#
4836             ExpectBound 2, 1, 2.0#
4837             ExpectSheet "bend_radius", 1.0#
4838             ExpectSheet "k_factor", 0.44#
4839             ExpectSheet "thickness", 2.0#
        Case 72
4841             ExpectVolume 11660.71#
4842             ExpectBound 0, -1, 0.0#
4843             ExpectBound 1, -1, 0.0#
4844             ExpectBound 2, -1, 0.0#
4845             ExpectBound 0, 1, 100.0#
4846             ExpectBound 1, 1, 60.0#
4847             ExpectBound 2, 1, 2.0#
4848             ExpectSheet "bend_radius", 1.0#
4849             ExpectSheet "k_factor", 0.44#
4850             ExpectSheet "thickness", 2.0#
        Case 73
4852             ExpectVolume 11660.71#
4853             ExpectBound 0, -1, 0.0#
4854             ExpectBound 1, -1, 0.0#
4855             ExpectBound 2, -1, 0.0#
4856             ExpectBound 0, 1, 100.0#
4857             ExpectBound 1, 1, 60.0#
4858             ExpectBound 2, 1, 2.0#
4859             ExpectSheet "bend_radius", 1.0#
4860             ExpectSheet "k_factor", 0.44#
4861             ExpectSheet "thickness", 2.0#
        Case 97
4863             ExpectVolume 792.06#
4864             ExpectBound 0, -1, -11.0#
4865             ExpectBound 1, -1, -0.997#
4866             ExpectBound 2, -1, -11.0#
4867             ExpectBound 0, 1, 11.0#
4868             ExpectBound 1, 1, 20.997#
4869             ExpectBound 2, 1, 11.0#
        Case 98
4871             ExpectVolume 792.06#
4872             ExpectBound 0, -1, -11.0#
4873             ExpectBound 1, -1, -20.997#
4874             ExpectBound 2, -1, -11.0#
4875             ExpectBound 0, 1, 11.0#
4876             ExpectBound 1, 1, 0.997#
4877             ExpectBound 2, 1, 11.0#
        Case 99
4879             ExpectVolume 792.06#
4880             ExpectBound 0, -1, -11.0#
4881             ExpectBound 1, -1, -0.997#
4882             ExpectBound 2, -1, -11.0#
4883             ExpectBound 0, 1, 11.0#
4884             ExpectBound 1, 1, 20.997#
4885             ExpectBound 2, 1, 11.0#
        Case 100
4887             ExpectVolume 792.06#
4888             ExpectBound 0, -1, -11.0#
4889             ExpectBound 1, -1, -0.997#
4890             ExpectBound 2, -1, -11.0#
4891             ExpectBound 0, 1, 11.0#
4892             ExpectBound 1, 1, 20.997#
4893             ExpectBound 2, 1, 11.0#
        Case 101
4895             ExpectVolume 792.06#
4896             ExpectBound 0, -1, -11.0#
4897             ExpectBound 1, -1, -0.997#
4898             ExpectBound 2, -1, -11.0#
4899             ExpectBound 0, 1, 11.0#
4900             ExpectBound 1, 1, 20.997#
4901             ExpectBound 2, 1, 11.0#
        Case 102
4903             ExpectVolume 1580.51#
4904             ExpectBound 1, -1, -1.0#
4905             ExpectBound 1, 1, 1.0#
4906             ExpectSize 0, 59.512#
4907             ExpectSize 1, 2.0#
4908             ExpectSize 2, 57.023#
        Case 103
4910             ExpectBound 1, -1, -0.997#
4911             ExpectBound 1, 1, 20.998#
4912             ExpectSize 0, 28.612#
4913             ExpectSize 1, 21.995#
4914             ExpectSize 2, 28.173#
        Case 104
4916             ExpectBound 0, -1, -11.0#
4917             ExpectBound 1, -1, -0.997#
4918             ExpectBound 2, -1, -11.0#
4919             ExpectBound 0, 1, 11.0#
4920             ExpectBound 2, 1, 11.0#
        Case 105
4922             ExpectVolume 9608.63#
4923             ExpectBound 0, -1, 0.0#
4924             ExpectBound 1, -1, 0.0#
4925             ExpectBound 2, -1, 0.0#
4926             ExpectBound 0, 1, 40.0#
4927             ExpectBound 1, 1, 30.0#
4928             ExpectBound 2, 1, 30.0#
    End Select
4930     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
4934     Select Case index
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
4959     Select Case index
        Case 49
4961             If number = 1 Then CandidateName = "length-less-thickness"
4962             If number = 2 Then CandidateName = "profile-less-thickness"
4963             If number = 3 Then CandidateName = "offset-less-thickness"
4964             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
4966             If number = 1 Then CandidateName = "length-less-thickness"
4967             If number = 2 Then CandidateName = "profile-less-thickness"
4968             If number = 3 Then CandidateName = "offset-less-thickness"
4969             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
4971             If number = 1 Then CandidateName = "length-less-thickness"
4972             If number = 2 Then CandidateName = "profile-less-thickness"
4973             If number = 3 Then CandidateName = "offset-less-thickness"
4974             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
4976             If number = 1 Then CandidateName = "length-less-thickness"
4977             If number = 2 Then CandidateName = "profile-less-thickness"
4978             If number = 3 Then CandidateName = "offset-less-thickness"
4979             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
4981             If number = 1 Then CandidateName = "length-less-thickness"
4982             If number = 2 Then CandidateName = "profile-less-thickness"
4983             If number = 3 Then CandidateName = "offset-less-thickness"
4984             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
4986             If number = 1 Then CandidateName = "length-less-thickness"
4987             If number = 2 Then CandidateName = "profile-less-thickness"
4988             If number = 3 Then CandidateName = "offset-less-thickness"
4989             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
4991             If number = 1 Then CandidateName = "reverse-false"
4992             If number = 2 Then CandidateName = "reverse-true"
4993             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4994             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
4996             If number = 1 Then CandidateName = "reverse-false"
4997             If number = 2 Then CandidateName = "reverse-true"
4998             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
4999             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5001             If number = 1 Then CandidateName = "reverse-false"
5002             If number = 2 Then CandidateName = "reverse-true"
5003             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5004             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5006             If number = 1 Then CandidateName = "reverse-false"
5007             If number = 2 Then CandidateName = "reverse-true"
5008             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5009             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5011             If number = 1 Then CandidateName = "length-less-thickness"
5012             If number = 2 Then CandidateName = "profile-less-thickness"
5013             If number = 3 Then CandidateName = "offset-less-thickness"
5014             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5016             If number = 1 Then CandidateName = "edge-distance-align1"
5017             If number = 2 Then CandidateName = "edge-distance-align2"
5018             If number = 3 Then CandidateName = "face-distance-align1"
5019             If number = 4 Then CandidateName = "face-distance-align2"
5020             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5022             If number = 1 Then CandidateName = "edge-start-vertex"
5023             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5024             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5025             If number = 4 Then CandidateName = "curve-start-vertex"
5026             If number = 5 Then CandidateName = "edge-end-vertex"
5027             If number = 6 Then CandidateName = "origin-on-curve"
        Case 98
5029             If number = 1 Then CandidateName = "edge-start-vertex"
5030             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5031             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5032             If number = 4 Then CandidateName = "curve-start-vertex"
5033             If number = 5 Then CandidateName = "edge-end-vertex"
5034             If number = 6 Then CandidateName = "origin-on-curve"
        Case 99
5036             If number = 1 Then CandidateName = "edge-start-vertex"
5037             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5038             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5039             If number = 4 Then CandidateName = "curve-start-vertex"
5040             If number = 5 Then CandidateName = "edge-end-vertex"
5041             If number = 6 Then CandidateName = "origin-on-curve"
        Case 100
5043             If number = 1 Then CandidateName = "edge-start-vertex"
5044             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5045             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5046             If number = 4 Then CandidateName = "curve-start-vertex"
5047             If number = 5 Then CandidateName = "edge-end-vertex"
5048             If number = 6 Then CandidateName = "origin-on-curve"
        Case 101
5050             If number = 1 Then CandidateName = "edge-start-vertex"
5051             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5052             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5053             If number = 4 Then CandidateName = "curve-start-vertex"
5054             If number = 5 Then CandidateName = "edge-end-vertex"
5055             If number = 6 Then CandidateName = "origin-on-curve"
        Case 102
5057             If number = 1 Then CandidateName = "edge-start-vertex"
5058             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5059             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5060             If number = 4 Then CandidateName = "curve-start-vertex"
5061             If number = 5 Then CandidateName = "edge-end-vertex"
5062             If number = 6 Then CandidateName = "origin-on-curve"
        Case 103
5064             If number = 1 Then CandidateName = "edge-start-vertex"
5065             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5066             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5067             If number = 4 Then CandidateName = "curve-start-vertex"
5068             If number = 5 Then CandidateName = "edge-end-vertex"
5069             If number = 6 Then CandidateName = "origin-on-curve"
        Case 104
5071             If number = 1 Then CandidateName = "modify-definition-revolution"
5072             If number = 2 Then CandidateName = "modify-definition-height"
5073             If number = 3 Then CandidateName = "height-pitch-cumulative-height"
5074             If number = 4 Then CandidateName = "revolution-pitch-revolutions"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5079     Select Case index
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
5191     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5195     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5201     Select Case index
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
5277             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5278             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5280             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5281             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5283             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5284             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5286             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5287             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5289             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5290             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5292             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5293             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5295             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5296             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5298             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5299             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5301             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5302             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5304             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5305             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5307             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5308             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5310             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5311             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5313             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5314             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5316             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5317             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5319             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5320             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5322             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5323             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5325             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5326             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5328             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5329             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5331             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5332             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5334             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5335             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5337             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5338             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5340             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5341             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5343             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5344             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5355             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5360     Select Case index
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
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5435     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5438     doc.ClearSelection2 True
5439     StartSketch "XY", Nothing, 0.0#
5440     p = LocalPoint(0.0#, 0.0#, 0.0#)
5441     q = p
5442     p(0) = p(0) - 0.01#
5443     p(1) = p(1) - 0.015#
5444     q(0) = q(0) + 0.01#
5445     q(1) = q(1) + 0.015#
5446     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5447     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5449     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5450     EndEntity
5451     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5452     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5453     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5455     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5457     doc.SketchManager.InsertSketch True
5458     Set feature = NewestFeature()
5459     Remember "0", feature
5460     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5461     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5463     doc.ClearSelection2 True
5464     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5466     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5468     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5469     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5478     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5481     doc.ClearSelection2 True
5482     StartSketch "XZ", Nothing, 0.0#
5483     p = LocalPoint(0.02#, 0.0#, 0.0#)
5484     q = LocalPoint(0.03#, 0.0#, 0.04#)
5485     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5486     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5488     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5489     EndEntity
5490     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5491     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5492     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5496     doc.SketchManager.InsertSketch True
5497     Set feature = NewestFeature()
5498     Remember "0", feature
5499     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5502     doc.ClearSelection2 True
5503     Set feature = Ref("last")
5504     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5506     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5508     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5510     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5512     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5513     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5522     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5525     doc.ClearSelection2 True
5526     StartSketch "XZ", Nothing, 0.0#
5527     p = LocalPoint(0.02#, 0.0#, 0.0#)
5528     q = LocalPoint(0.03#, 0.0#, 0.04#)
5529     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5530     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5532     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5533     EndEntity
5534     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5535     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5536     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5538     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5540     doc.SketchManager.InsertSketch True
5541     Set feature = NewestFeature()
5542     Remember "0", feature
5543     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5546     doc.ClearSelection2 True
5547     Set feature = Ref("last")
5548     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5550     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5552     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5554     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5556     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5557     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5566     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5569     doc.ClearSelection2 True
5570     StartSketch "XY", Nothing, 0.0#
5571     p = LocalPoint(0.0#, 0.0#, 0.0#)
5572     q = p
5573     p(0) = p(0) - 0.01#
5574     p(1) = p(1) - 0.015#
5575     q(0) = q(0) + 0.01#
5576     q(1) = q(1) + 0.015#
5577     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5578     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5580     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5581     EndEntity
5582     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5583     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5584     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5586     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5588     doc.SketchManager.InsertSketch True
5589     Set feature = NewestFeature()
5590     Remember "0", feature
5591     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5594     doc.ClearSelection2 True
5595     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5597     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5599     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5600     Remember "1", feature
5601     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5602     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5604     doc.ClearSelection2 True
5605     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5606     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5608     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5609     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5618     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5621     doc.ClearSelection2 True
5622     StartSketch "XY", Nothing, 0.0#
5623     p = LocalPoint(0.0#, 0.0#, 0.0#)
5624     q = p
5625     p(0) = p(0) - 0.01#
5626     p(1) = p(1) - 0.015#
5627     q(0) = q(0) + 0.01#
5628     q(1) = q(1) + 0.015#
5629     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5630     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5632     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5633     EndEntity
5634     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5635     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5636     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5638     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5640     doc.SketchManager.InsertSketch True
5641     Set feature = NewestFeature()
5642     Remember "0", feature
5643     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5646     doc.ClearSelection2 True
5647     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5649     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5651     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5652     Remember "1", feature
5653     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5656     doc.ClearSelection2 True
5657     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5658     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5660     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5661     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5669     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5672     doc.ClearSelection2 True
5673     StartSketch "XY", Nothing, 0.0#
5674     p = LocalPoint(0.0#, 0.0#, 0.0#)
5675     q = p
5676     p(0) = p(0) - 0.01#
5677     p(1) = p(1) - 0.015#
5678     q(0) = q(0) + 0.01#
5679     q(1) = q(1) + 0.015#
5680     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5681     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5683     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5684     EndEntity
5685     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5686     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5687     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5689     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5691     doc.SketchManager.InsertSketch True
5692     Set feature = NewestFeature()
5693     Remember "0", feature
5694     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5697     doc.ClearSelection2 True
5698     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5700     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5702     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5703     Remember "1", feature
5704     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5707     doc.ClearSelection2 True
5708     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5710     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5711     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5712     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5720     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5721     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5723     doc.ClearSelection2 True
5724     StartSketch "XY", Nothing, 0.0#
5725     p = LocalPoint(0.0#, 0.0#, 0.0#)
5726     q = p
5727     p(0) = p(0) - 0.01#
5728     p(1) = p(1) - 0.015#
5729     q(0) = q(0) + 0.01#
5730     q(1) = q(1) + 0.015#
5731     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5732     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5734     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5735     EndEntity
5736     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5737     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5738     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5740     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5742     doc.SketchManager.InsertSketch True
5743     Set feature = NewestFeature()
5744     Remember "0", feature
5745     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5748     doc.ClearSelection2 True
5749     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5751     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5753     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5754     Remember "1", feature
5755     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5756     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5758     doc.ClearSelection2 True
5759     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5761     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5762     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5763     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5771     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5774     doc.ClearSelection2 True
5775     StartSketch "XY", Nothing, 0.0#
5776     p = LocalPoint(0.0#, 0.0#, 0.0#)
5777     q = p
5778     p(0) = p(0) - 0.01#
5779     p(1) = p(1) - 0.015#
5780     q(0) = q(0) + 0.01#
5781     q(1) = q(1) + 0.015#
5782     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5783     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5785     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5786     EndEntity
5787     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5788     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5789     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5791     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5793     doc.SketchManager.InsertSketch True
5794     Set feature = NewestFeature()
5795     Remember "0", feature
5796     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5799     doc.ClearSelection2 True
5800     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5802     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5804     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5805     Remember "1", feature
5806     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5809     doc.ClearSelection2 True
5810     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5811     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5813     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5814     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5815     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5825     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5826     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5828     doc.ClearSelection2 True
5829     StartSketch "XY", Nothing, 0.0#
5830     p = LocalPoint(0.0#, 0.0#, 0.0#)
5831     q = p
5832     p(0) = p(0) - 0.01#
5833     p(1) = p(1) - 0.015#
5834     q(0) = q(0) + 0.01#
5835     q(1) = q(1) + 0.015#
5836     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5837     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5839     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5840     EndEntity
5841     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5842     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5843     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5845     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5847     doc.SketchManager.InsertSketch True
5848     Set feature = NewestFeature()
5849     Remember "0", feature
5850     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5853     doc.ClearSelection2 True
5854     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5856     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5858     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5859     Remember "1", feature
5860     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5863     doc.ClearSelection2 True
5864     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5865     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5866     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5867     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5869     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5870     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5871     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5872     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5873     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5883     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5886     doc.ClearSelection2 True
5887     StartSketch "XY", Nothing, 0.0#
5888     p = LocalPoint(0.0#, 0.0#, 0.0#)
5889     q = p
5890     p(0) = p(0) - 0.01#
5891     p(1) = p(1) - 0.015#
5892     q(0) = q(0) + 0.01#
5893     q(1) = q(1) + 0.015#
5894     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5895     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5897     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5898     EndEntity
5899     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5900     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5901     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5903     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5905     doc.SketchManager.InsertSketch True
5906     Set feature = NewestFeature()
5907     Remember "0", feature
5908     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5909     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5911     doc.ClearSelection2 True
5912     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5914     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5916     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5917     Remember "1", feature
5918     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5921     doc.ClearSelection2 True
5922     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5923     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5924     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5925     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5927     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5928     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5929     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5930     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5931     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5939     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5942     doc.ClearSelection2 True
5943     StartSketch "XY", Nothing, 0.0#
5944     p = LocalPoint(0.0#, 0.0#, 0.0#)
5945     q = p
5946     p(0) = p(0) - 0.01#
5947     p(1) = p(1) - 0.015#
5948     q(0) = q(0) + 0.01#
5949     q(1) = q(1) + 0.015#
5950     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5951     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5953     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5954     EndEntity
5955     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5956     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5957     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5959     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5961     doc.SketchManager.InsertSketch True
5962     Set feature = NewestFeature()
5963     Remember "0", feature
5964     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5965     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5967     doc.ClearSelection2 True
5968     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5970     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5972     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5973     Remember "1", feature
5974     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5977     doc.ClearSelection2 True
5978     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5980     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5981     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5982     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5990     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5991     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5993     doc.ClearSelection2 True
5994     StartSketch "XY", Nothing, 0.0#
5995     p = LocalPoint(0.0#, 0.0#, 0.0#)
5996     q = p
5997     p(0) = p(0) - 0.01#
5998     p(1) = p(1) - 0.015#
5999     q(0) = q(0) + 0.01#
6000     q(1) = q(1) + 0.015#
6001     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6002     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6004     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6005     EndEntity
6006     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6007     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6008     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6010     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6012     doc.SketchManager.InsertSketch True
6013     Set feature = NewestFeature()
6014     Remember "0", feature
6015     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6018     doc.ClearSelection2 True
6019     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6021     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6023     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6024     Remember "1", feature
6025     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6028     doc.ClearSelection2 True
6029     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6031     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6032     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6033     Remember "2", feature
End Sub

Private Sub Build13()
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
6076     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6079     doc.ClearSelection2 True
6080     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6081     If swMajor >= 34 Then
6082         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6084         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6087         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6089     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6090     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6098     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6101     doc.ClearSelection2 True
6102     StartSketch "XY", Nothing, 0.0#
6103     p = LocalPoint(0.0#, 0.0#, 0.0#)
6104     q = p
6105     p(0) = p(0) - 0.01#
6106     p(1) = p(1) - 0.015#
6107     q(0) = q(0) + 0.01#
6108     q(1) = q(1) + 0.015#
6109     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6110     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6112     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6113     EndEntity
6114     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6115     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6116     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6118     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6120     doc.SketchManager.InsertSketch True
6121     Set feature = NewestFeature()
6122     Remember "0", feature
6123     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6126     doc.ClearSelection2 True
6127     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6129     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6131     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6132     Remember "1", feature
6133     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6136     doc.ClearSelection2 True
6137     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6138     If swMajor >= 34 Then
6139         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6141         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6144         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6146     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6147     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6155     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6158     doc.ClearSelection2 True
6159     StartSketch "XY", Nothing, 0.0#
6160     p = LocalPoint(0.0#, 0.0#, 0.0#)
6161     q = p
6162     p(0) = p(0) - 0.01#
6163     p(1) = p(1) - 0.015#
6164     q(0) = q(0) + 0.01#
6165     q(1) = q(1) + 0.015#
6166     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6167     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6169     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6170     EndEntity
6171     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6172     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6173     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6175     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6177     doc.SketchManager.InsertSketch True
6178     Set feature = NewestFeature()
6179     Remember "0", feature
6180     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6181     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6183     doc.ClearSelection2 True
6184     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6186     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6188     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6189     Remember "1", feature
6190     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6193     doc.ClearSelection2 True
6194     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6195     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6196     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6204     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6207     doc.ClearSelection2 True
6208     StartSketch "XY", Nothing, 0.0#
6209     p = LocalPoint(0.0#, 0.0#, 0.0#)
6210     q = p
6211     p(0) = p(0) - 0.01#
6212     p(1) = p(1) - 0.015#
6213     q(0) = q(0) + 0.01#
6214     q(1) = q(1) + 0.015#
6215     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6216     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6218     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6219     EndEntity
6220     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6221     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6222     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6224     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6226     doc.SketchManager.InsertSketch True
6227     Set feature = NewestFeature()
6228     Remember "0", feature
6229     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6230     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6232     doc.ClearSelection2 True
6233     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6235     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6237     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6238     Remember "1", feature
6239     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6242     doc.ClearSelection2 True
6243     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6244     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6245     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6253     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6256     doc.ClearSelection2 True
6257     StartSketch "XY", Nothing, 0.0#
6258     p = LocalPoint(0.0#, 0.0#, 0.0#)
6259     q = p
6260     p(0) = p(0) - 0.01#
6261     p(1) = p(1) - 0.015#
6262     q(0) = q(0) + 0.01#
6263     q(1) = q(1) + 0.015#
6264     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6265     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6267     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6268     EndEntity
6269     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6270     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6271     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6273     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6275     doc.SketchManager.InsertSketch True
6276     Set feature = NewestFeature()
6277     Remember "0", feature
6278     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6281     doc.ClearSelection2 True
6282     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6284     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6286     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6287     Remember "1", feature
6288     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6291     doc.ClearSelection2 True
6292     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6294     doc.InsertFeatureShell 0.0015#, False
6295     Set feature = NewestFeature()
6296     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6298     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6299     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6307     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6310     doc.ClearSelection2 True
6311     StartSketch "XY", Nothing, 0.0#
6312     p = LocalPoint(0.0#, 0.0#, 0.0#)
6313     q = p
6314     p(0) = p(0) - 0.01#
6315     p(1) = p(1) - 0.015#
6316     q(0) = q(0) + 0.01#
6317     q(1) = q(1) + 0.015#
6318     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6319     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6321     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6322     EndEntity
6323     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6324     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6325     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6327     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6329     doc.SketchManager.InsertSketch True
6330     Set feature = NewestFeature()
6331     Remember "0", feature
6332     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6335     doc.ClearSelection2 True
6336     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6338     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6340     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6341     Remember "1", feature
6342     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6345     doc.ClearSelection2 True
6346     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6348     doc.InsertFeatureShell 0.002#, False
6349     Set feature = NewestFeature()
6350     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6352     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6353     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6364     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6365     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6367     doc.ClearSelection2 True
6368     StartSketch "XY", Nothing, 0.0#
6369     p = LocalPoint(0.0#, 0.0#, 0.0#)
6370     q = LocalPoint(0.06#, 0.04#, 0.0#)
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
6385     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6388     doc.ClearSelection2 True
6389     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6391     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6393     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6394     Remember "1", feature
6395     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6398     doc.ClearSelection2 True
6399     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6400     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6402     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6403     Remember "hole", feature
6404     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6407     doc.ClearSelection2 True
6408     Set axis1 = WorldAxis(1, 0, 0)
6409     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6411     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6413     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6415     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6416     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6418     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6420     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6421     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6432     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6433     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6435     doc.ClearSelection2 True
6436     StartSketch "XY", Nothing, 0.0#
6437     p = LocalPoint(0.0#, 0.0#, 0.0#)
6438     q = LocalPoint(0.06#, 0.04#, 0.0#)
6439     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6440     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6442     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6443     EndEntity
6444     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6445     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6446     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6448     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6450     doc.SketchManager.InsertSketch True
6451     Set feature = NewestFeature()
6452     Remember "0", feature
6453     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6454     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6456     doc.ClearSelection2 True
6457     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6459     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6461     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6462     Remember "1", feature
6463     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6466     doc.ClearSelection2 True
6467     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6468     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6470     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6471     Remember "hole", feature
6472     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6475     doc.ClearSelection2 True
6476     Set axis1 = WorldAxis(1, 0, 0)
6477     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6479     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6481     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6483     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6484     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6486     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6488     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6489     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6498     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6501     doc.ClearSelection2 True
6502     StartSketch "XY", Nothing, 0.0#
6503     p = LocalPoint(0.0#, 0.0#, 0.0#)
6504     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6505     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6507     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6508     EndEntity
6509     Require segment, "Sketch entity creation failed"
6510     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6512     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6514     doc.SketchManager.InsertSketch True
6515     Set feature = NewestFeature()
6516     Remember "0", feature
6517     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6518     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6520     doc.ClearSelection2 True
6521     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6523     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6525     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6526     Remember "1", feature
6527     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6530     doc.ClearSelection2 True
6531     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6532     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6534     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6535     Remember "hole", feature
6536     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6539     doc.ClearSelection2 True
6540     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6542     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6544     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6545     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6547     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6549     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6550     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6559     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6562     doc.ClearSelection2 True
6563     StartSketch "XY", Nothing, 0.0#
6564     p = LocalPoint(0.0#, 0.0#, 0.0#)
6565     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6566     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6568     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6569     EndEntity
6570     Require segment, "Sketch entity creation failed"
6571     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6573     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6575     doc.SketchManager.InsertSketch True
6576     Set feature = NewestFeature()
6577     Remember "0", feature
6578     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6581     doc.ClearSelection2 True
6582     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6584     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6586     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6587     Remember "1", feature
6588     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6591     doc.ClearSelection2 True
6592     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6593     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6595     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6596     Remember "hole", feature
6597     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6600     doc.ClearSelection2 True
6601     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6603     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6605     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6606     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6608     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6610     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6611     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6619     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6622     doc.ClearSelection2 True
6623     StartSketch "XY", Nothing, 0.0#
6624     p = LocalPoint(0.0#, 0.0#, 0.0#)
6625     q = p
6626     p(0) = p(0) - 0.01#
6627     p(1) = p(1) - 0.015#
6628     q(0) = q(0) + 0.01#
6629     q(1) = q(1) + 0.015#
6630     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6631     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6633     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6634     EndEntity
6635     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6636     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6637     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6639     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6641     doc.SketchManager.InsertSketch True
6642     Set feature = NewestFeature()
6643     Remember "0", feature
6644     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6645     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6647     doc.ClearSelection2 True
6648     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6650     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6652     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6653     Remember "1", feature
6654     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6657     doc.ClearSelection2 True
6658     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6659     p = LocalPoint(0.0#, 0.015#, 0.005#)
6660     q = p
6661     p(0) = p(0) - 0.0025#
6662     p(1) = p(1) - 0.0025#
6663     q(0) = q(0) + 0.0025#
6664     q(1) = q(1) + 0.0025#
6665     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6666     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6668     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6669     EndEntity
6670     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6671     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6672     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6674     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6676     doc.SketchManager.InsertSketch True
6677     Set feature = NewestFeature()
6678     Remember "boss_profile", feature
6679     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6682     doc.ClearSelection2 True
6683     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6685     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6687     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6688     Remember "boss", feature
6689     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6692     doc.ClearSelection2 True
6693     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6695     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6697     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6698     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6700     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6702     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6703     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6711     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6714     doc.ClearSelection2 True
6715     StartSketch "XY", Nothing, 0.0#
6716     p = LocalPoint(0.0#, 0.0#, 0.0#)
6717     q = p
6718     p(0) = p(0) - 0.01#
6719     p(1) = p(1) - 0.015#
6720     q(0) = q(0) + 0.01#
6721     q(1) = q(1) + 0.015#
6722     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6723     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6725     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6726     EndEntity
6727     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6728     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6729     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6731     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6733     doc.SketchManager.InsertSketch True
6734     Set feature = NewestFeature()
6735     Remember "0", feature
6736     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6739     doc.ClearSelection2 True
6740     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6742     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6744     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6745     Remember "1", feature
6746     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6749     doc.ClearSelection2 True
6750     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6751     p = LocalPoint(0.0#, 0.015#, 0.005#)
6752     q = p
6753     p(0) = p(0) - 0.003#
6754     p(1) = p(1) - 0.0025#
6755     q(0) = q(0) + 0.003#
6756     q(1) = q(1) + 0.0025#
6757     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6758     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6760     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6761     EndEntity
6762     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6763     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6764     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6766     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6768     doc.SketchManager.InsertSketch True
6769     Set feature = NewestFeature()
6770     Remember "boss_profile", feature
6771     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6774     doc.ClearSelection2 True
6775     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6777     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6779     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6780     Remember "boss", feature
6781     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6782     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6784     doc.ClearSelection2 True
6785     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6787     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6789     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6790     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6792     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6794     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6795     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6804     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6807     doc.ClearSelection2 True
6808     StartSketch "XY", Nothing, 0.0#
6809     p = LocalPoint(0.0#, 0.0#, 0.0#)
6810     q = LocalPoint(0.03#, 0.0#, 0.0#)
6811     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6812     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6814     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6815     EndEntity
6816     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6818     segment.ConstructionGeometry = False
6819     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6820     p = LocalPoint(0.03#, 0.0#, 0.0#)
6821     q = LocalPoint(0.04#, 0.01#, 0.0#)
6822     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6823     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6824     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6826     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6827     EndEntity
6828     Require segment, "Sketch entity creation failed"
6829     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6830     p = LocalPoint(0.04#, 0.01#, 0.0#)
6831     q = LocalPoint(0.04#, 0.03#, 0.0#)
6832     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6833     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6835     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6836     EndEntity
6837     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6839     segment.ConstructionGeometry = False
6840     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6842     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6844     doc.SketchManager.InsertSketch True
6845     Set feature = NewestFeature()
6846     Remember "path", feature
6847     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6848     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6850     doc.ClearSelection2 True
6851     StartSketch "YZ", Nothing, 0.0#
6852     p = LocalPoint(0.0#, 0.0#, 0.0#)
6853     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6854     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6856     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6857     EndEntity
6858     Require segment, "Sketch entity creation failed"
6859     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6861     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6863     doc.SketchManager.InsertSketch True
6864     Set feature = NewestFeature()
6865     Remember "profile", feature
6866     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6869     doc.ClearSelection2 True
6870     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6872     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6873     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6875     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6877     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6878     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6887     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6890     doc.ClearSelection2 True
6891     StartSketch "XY", Nothing, 0.0#
6892     p = LocalPoint(0.0#, 0.0#, 0.0#)
6893     q = LocalPoint(0.03#, 0.0#, 0.0#)
6894     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6895     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6897     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6898     EndEntity
6899     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6901     segment.ConstructionGeometry = False
6902     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6903     p = LocalPoint(0.03#, 0.0#, 0.0#)
6904     q = LocalPoint(0.04#, 0.01#, 0.0#)
6905     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6906     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6907     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6909     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6910     EndEntity
6911     Require segment, "Sketch entity creation failed"
6912     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6913     p = LocalPoint(0.04#, 0.01#, 0.0#)
6914     q = LocalPoint(0.04#, 0.03#, 0.0#)
6915     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6916     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6918     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6919     EndEntity
6920     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6922     segment.ConstructionGeometry = False
6923     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6925     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6927     doc.SketchManager.InsertSketch True
6928     Set feature = NewestFeature()
6929     Remember "path", feature
6930     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6933     doc.ClearSelection2 True
6934     StartSketch "YZ", Nothing, 0.0#
6935     p = LocalPoint(0.0#, 0.0#, 0.0#)
6936     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6937     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6939     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6940     EndEntity
6941     Require segment, "Sketch entity creation failed"
6942     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6944     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6946     doc.SketchManager.InsertSketch True
6947     Set feature = NewestFeature()
6948     Remember "profile", feature
6949     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6952     doc.ClearSelection2 True
6953     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6955     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6956     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6958     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6960     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6961     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6970     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6973     doc.ClearSelection2 True
6974     StartSketch "XY", Nothing, 0.0#
6975     p = LocalPoint(0.0#, 0.0#, 0.0#)
6976     q = p
6977     p(0) = p(0) - 0.01#
6978     p(1) = p(1) - 0.01#
6979     q(0) = q(0) + 0.01#
6980     q(1) = q(1) + 0.01#
6981     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6982     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6984     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6985     EndEntity
6986     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6987     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6988     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6990     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6992     doc.SketchManager.InsertSketch True
6993     Set feature = NewestFeature()
6994     Remember "bottom", feature
6995     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6998     doc.ClearSelection2 True
6999     StartSketch "XY", Nothing, 0.03#
7000     p = LocalPoint(0.0#, 0.0#, 0.03#)
7001     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7002     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7004     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7005     EndEntity
7006     Require segment, "Sketch entity creation failed"
7007     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7009     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7011     doc.SketchManager.InsertSketch True
7012     Set feature = NewestFeature()
7013     Remember "top", feature
7014     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7017     doc.ClearSelection2 True
7018     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7020     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7021     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7023     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7025     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7026     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7035     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7038     doc.ClearSelection2 True
7039     StartSketch "XY", Nothing, 0.0#
7040     p = LocalPoint(0.0#, 0.0#, 0.0#)
7041     q = p
7042     p(0) = p(0) - 0.01#
7043     p(1) = p(1) - 0.01#
7044     q(0) = q(0) + 0.01#
7045     q(1) = q(1) + 0.01#
7046     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7047     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7049     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7050     EndEntity
7051     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7052     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7053     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7055     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7057     doc.SketchManager.InsertSketch True
7058     Set feature = NewestFeature()
7059     Remember "bottom", feature
7060     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7063     doc.ClearSelection2 True
7064     StartSketch "XY", Nothing, 0.04#
7065     p = LocalPoint(0.0#, 0.0#, 0.04#)
7066     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7067     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7069     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7070     EndEntity
7071     Require segment, "Sketch entity creation failed"
7072     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7074     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7076     doc.SketchManager.InsertSketch True
7077     Set feature = NewestFeature()
7078     Remember "top", feature
7079     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7082     doc.ClearSelection2 True
7083     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7085     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7086     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7088     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7090     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7091     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7100     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7103     doc.ClearSelection2 True
7104     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7106     Set feature = doc.FirstFeature()
7107     Remember "0", feature
7108     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7109     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7111     doc.ClearSelection2 True
7112     StartSketch "XY", Nothing, 0.0#
7113     p = LocalPoint(0.0#, 0.0#, 0.0#)
7114     q = p
7115     p(0) = p(0) - 0.01#
7116     p(1) = p(1) - 0.015#
7117     q(0) = q(0) + 0.01#
7118     q(1) = q(1) + 0.015#
7119     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7120     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7122     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7123     EndEntity
7124     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7125     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7126     Set widthDimension = lastDimension
7127     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7129     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7131     doc.SketchManager.InsertSketch True
7132     Set feature = NewestFeature()
7133     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7134     Set widthDimension = Nothing
7135     Remember "1", feature
7136     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7139     doc.ClearSelection2 True
7140     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7142     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7144     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7145     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7147     Set display = feature.GetFirstDisplayDimension()
7148     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7150     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7151     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7160     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7163     doc.ClearSelection2 True
7164     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7166     Set feature = doc.FirstFeature()
7167     Remember "0", feature
7168     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7171     doc.ClearSelection2 True
7172     StartSketch "XY", Nothing, 0.0#
7173     p = LocalPoint(0.0#, 0.0#, 0.0#)
7174     q = p
7175     p(0) = p(0) - 0.0125#
7176     p(1) = p(1) - 0.015#
7177     q(0) = q(0) + 0.0125#
7178     q(1) = q(1) + 0.015#
7179     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7180     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7182     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7183     EndEntity
7184     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7185     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7186     Set widthDimension = lastDimension
7187     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7189     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7191     doc.SketchManager.InsertSketch True
7192     Set feature = NewestFeature()
7193     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7194     Set widthDimension = Nothing
7195     Remember "1", feature
7196     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7199     doc.ClearSelection2 True
7200     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7202     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7204     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7205     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7207     Set display = feature.GetFirstDisplayDimension()
7208     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7210     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7211     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7218     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7221     doc.ClearSelection2 True
7222     StartSketch "XY", Nothing, 0.015#
7223     p = LocalPoint(0.0#, 0.0#, 0.015#)
7224     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7225     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7227     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7228     EndEntity
7229     Require segment, "Sketch entity creation failed"
7230     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7232     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7234     doc.SketchManager.InsertSketch True
7235     Set feature = NewestFeature()
7236     Remember "0", feature
7237     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7240     doc.ClearSelection2 True
7241     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7243     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7245     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7246     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7253     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7256     doc.ClearSelection2 True
7257     StartSketch "XY", Nothing, 0.02#
7258     p = LocalPoint(0.0#, 0.0#, 0.02#)
7259     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7260     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7262     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7263     EndEntity
7264     Require segment, "Sketch entity creation failed"
7265     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7267     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7269     doc.SketchManager.InsertSketch True
7270     Set feature = NewestFeature()
7271     Remember "0", feature
7272     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7275     doc.ClearSelection2 True
7276     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7278     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7280     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7281     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7289     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7292     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7294     doc.SketchManager.Insert3DSketch True
7295     p = Array(0.0#, 0.0#, 0.0#)
7296     q = Array(0.02#, 0.0#, 0.0#)
7297     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7298     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7300     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7301     EndEntity
7302     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7304     segment.ConstructionGeometry = False
7305     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7306     p = Array(0.02#, 0.0#, 0.0#)
7307     q = Array(0.02#, 0.02#, 0.01#)
7308     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7309     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7311     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7312     EndEntity
7313     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7315     segment.ConstructionGeometry = False
7316     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7318     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7320     doc.SketchManager.Insert3DSketch True
7321     Set feature = NewestFeature()
7322     Remember "path", feature
7323     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7326     doc.ClearSelection2 True
7327     StartSketch "YZ", Nothing, 0.0#
7328     p = LocalPoint(0.0#, 0.0#, 0.0#)
7329     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7330     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7332     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7333     EndEntity
7334     Require segment, "Sketch entity creation failed"
7335     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7337     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7339     doc.SketchManager.InsertSketch True
7340     Set feature = NewestFeature()
7341     Remember "profile", feature
7342     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7345     doc.ClearSelection2 True
7346     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7348     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7349     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7351     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7353     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7354     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7362     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7365     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7367     doc.SketchManager.Insert3DSketch True
7368     p = Array(0.0#, 0.0#, 0.0#)
7369     q = Array(0.02#, 0.0#, 0.0#)
7370     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7371     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7373     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7374     EndEntity
7375     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7377     segment.ConstructionGeometry = False
7378     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7379     p = Array(0.02#, 0.0#, 0.0#)
7380     q = Array(0.02#, 0.02#, 0.015#)
7381     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7382     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7384     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7385     EndEntity
7386     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7388     segment.ConstructionGeometry = False
7389     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7391     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7393     doc.SketchManager.Insert3DSketch True
7394     Set feature = NewestFeature()
7395     Remember "path", feature
7396     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7399     doc.ClearSelection2 True
7400     StartSketch "YZ", Nothing, 0.0#
7401     p = LocalPoint(0.0#, 0.0#, 0.0#)
7402     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7403     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7405     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7406     EndEntity
7407     Require segment, "Sketch entity creation failed"
7408     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7410     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7412     doc.SketchManager.InsertSketch True
7413     Set feature = NewestFeature()
7414     Remember "profile", feature
7415     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7418     doc.ClearSelection2 True
7419     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7421     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7422     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7424     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7426     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7427     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7436     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7439     doc.ClearSelection2 True
7440     StartSketch "XY", Nothing, 0.0#
7441     p = LocalPoint(0.0#, 0.0#, 0.0#)
7442     q = p
7443     p(0) = p(0) - 0.01#
7444     p(1) = p(1) - 0.015#
7445     q(0) = q(0) + 0.01#
7446     q(1) = q(1) + 0.015#
7447     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7448     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7450     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7451     EndEntity
7452     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7453     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7454     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7456     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7458     doc.SketchManager.InsertSketch True
7459     Set feature = NewestFeature()
7460     Remember "0", feature
7461     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7464     doc.ClearSelection2 True
7465     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7467     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7469     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7470     Remember "1", feature
7471     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7474     doc.ClearSelection2 True
7475     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7477     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7479     doc.GraphicsRedraw2
7480     Set feature = lastFeature
7481     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7490     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7491     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7493     doc.ClearSelection2 True
7494     StartSketch "XY", Nothing, 0.0#
7495     p = LocalPoint(0.0#, 0.0#, 0.0#)
7496     q = p
7497     p(0) = p(0) - 0.01#
7498     p(1) = p(1) - 0.015#
7499     q(0) = q(0) + 0.01#
7500     q(1) = q(1) + 0.015#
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
7515     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7518     doc.ClearSelection2 True
7519     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7521     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7523     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7524     Remember "1", feature
7525     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7528     doc.ClearSelection2 True
7529     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7531     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7533     doc.GraphicsRedraw2
7534     Set feature = lastFeature
7535     Remember "2", feature
7536     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7539     doc.ClearSelection2 True
7540     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7542     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7544     doc.GraphicsRedraw2
7545     Set feature = lastFeature
7546     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7553     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7556     doc.ClearSelection2 True
7557     StartSketch "XY", Nothing, 0.0#
7558     p = LocalPoint(0.0#, 0.0#, 0.0#)
7559     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7560     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7562     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7563     EndEntity
7564     Require segment, "Sketch entity creation failed"
7565     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7567     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7569     doc.SketchManager.InsertSketch True
7570     Set feature = NewestFeature()
7571     Remember "0", feature
7572     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7575     doc.ClearSelection2 True
7576     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7578     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7580     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7581     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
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
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7623     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7626     doc.ClearSelection2 True
7627     StartSketch "XY", Nothing, 0.0#
7628     p = LocalPoint(0.0#, 0.0#, 0.0#)
7629     q = LocalPoint(0.1#, 0.06#, 0.0#)
7630     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7631     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7633     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7634     EndEntity
7635     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7636     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7637     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7639     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7641     doc.SketchManager.InsertSketch True
7642     Set feature = NewestFeature()
7643     Remember "0", feature
7644     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7645     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7647     doc.ClearSelection2 True
7648     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7649     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7658     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7661     doc.ClearSelection2 True
7662     StartSketch "XY", Nothing, 0.0#
7663     p = LocalPoint(0.0#, 0.0#, 0.0#)
7664     q = LocalPoint(0.1#, 0.06#, 0.0#)
7665     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7666     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7668     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7669     EndEntity
7670     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7671     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7672     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7674     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7676     doc.SketchManager.InsertSketch True
7677     Set feature = NewestFeature()
7678     Remember "0", feature
7679     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7682     doc.ClearSelection2 True
7683     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7684     Remember "1", feature
7685     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7688     doc.ClearSelection2 True
7689     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7690     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7691     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7700     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7703     doc.ClearSelection2 True
7704     StartSketch "XY", Nothing, 0.0#
7705     p = LocalPoint(0.0#, 0.0#, 0.0#)
7706     q = LocalPoint(0.1#, 0.06#, 0.0#)
7707     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7708     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7710     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7711     EndEntity
7712     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7713     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7714     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7716     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7718     doc.SketchManager.InsertSketch True
7719     Set feature = NewestFeature()
7720     Remember "0", feature
7721     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7724     doc.ClearSelection2 True
7725     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7726     Remember "1", feature
7727     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7728     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7730     doc.ClearSelection2 True
7731     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7732     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7733     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7742     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7745     doc.ClearSelection2 True
7746     StartSketch "XY", Nothing, 0.0#
7747     p = LocalPoint(0.0#, 0.0#, 0.0#)
7748     q = LocalPoint(0.1#, 0.06#, 0.0#)
7749     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7750     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7752     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7753     EndEntity
7754     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7755     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7756     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7758     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7760     doc.SketchManager.InsertSketch True
7761     Set feature = NewestFeature()
7762     Remember "0", feature
7763     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7766     doc.ClearSelection2 True
7767     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7768     Remember "1", feature
7769     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7772     doc.ClearSelection2 True
7773     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7774     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7775     Remember "2", feature
End Sub

Private Sub Build43()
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
7811     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7814     doc.ClearSelection2 True
7815     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7816     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7817     Remember "2", feature
End Sub

Private Sub Build44()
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
7853     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7856     doc.ClearSelection2 True
7857     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7858     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7859     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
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
7896     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7899     doc.ClearSelection2 True
7900     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7901     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7902     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7903     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7913     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7916     doc.ClearSelection2 True
7917     StartSketch "XY", Nothing, 0.0#
7918     p = LocalPoint(0.0#, 0.0#, 0.0#)
7919     q = LocalPoint(0.1#, 0.06#, 0.0#)
7920     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7921     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7923     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7924     EndEntity
7925     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7926     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7927     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7929     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7931     doc.SketchManager.InsertSketch True
7932     Set feature = NewestFeature()
7933     Remember "0", feature
7934     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7937     doc.ClearSelection2 True
7938     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7939     Remember "1", feature
7940     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7943     doc.ClearSelection2 True
7944     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7945     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7946     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7947     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7956     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7959     doc.ClearSelection2 True
7960     StartSketch "XY", Nothing, 0.0#
7961     p = LocalPoint(0.0#, 0.0#, 0.0#)
7962     q = LocalPoint(0.1#, 0.06#, 0.0#)
7963     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7964     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7966     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7967     EndEntity
7968     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7969     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7970     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7972     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7974     doc.SketchManager.InsertSketch True
7975     Set feature = NewestFeature()
7976     Remember "0", feature
7977     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7978     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7980     doc.ClearSelection2 True
7981     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7982     Remember "1", feature
7983     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7984     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7986     doc.ClearSelection2 True
7987     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7988     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7989     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8002     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8005     doc.ClearSelection2 True
8006     StartSketch "XY", Nothing, 0.0#
8007     p = LocalPoint(0.0#, 0.0#, 0.0#)
8008     q = LocalPoint(0.1#, 0.06#, 0.0#)
8009     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8010     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8012     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8013     EndEntity
8014     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8015     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8016     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8018     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8020     doc.SketchManager.InsertSketch True
8021     Set feature = NewestFeature()
8022     Remember "0", feature
8023     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8024     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8026     doc.ClearSelection2 True
8027     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8028     Remember "1", feature
8029     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8030     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8032     doc.ClearSelection2 True
8033     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8034     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8035     Set flangeEdges(0) = segment
8036     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8037     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8038     Set flangeEdges(1) = segment
8039     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8040     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8041     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8042     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8051     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8054     doc.ClearSelection2 True
8055     StartSketch "XY", Nothing, 0.0#
8056     p = LocalPoint(0.0#, 0.0#, 0.0#)
8057     q = LocalPoint(0.1#, 0.06#, 0.0#)
8058     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8059     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8061     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8062     EndEntity
8063     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8064     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8065     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8067     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8069     doc.SketchManager.InsertSketch True
8070     Set feature = NewestFeature()
8071     Remember "0", feature
8072     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8075     doc.ClearSelection2 True
8076     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8077     Remember "1", feature
8078     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8081     doc.ClearSelection2 True
8082     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8083     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8084     Set flangeEdges(0) = segment
8085     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8086     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8087     Set flangeEdges(1) = segment
8088     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8089     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8090     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8091     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8100     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8103     doc.ClearSelection2 True
8104     StartSketch "XY", Nothing, 0.0#
8105     p = LocalPoint(0.0#, 0.0#, 0.0#)
8106     q = LocalPoint(0.1#, 0.06#, 0.0#)
8107     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8108     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8110     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8111     EndEntity
8112     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8113     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8114     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8116     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8118     doc.SketchManager.InsertSketch True
8119     Set feature = NewestFeature()
8120     Remember "0", feature
8121     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8124     doc.ClearSelection2 True
8125     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8126     Remember "1", feature
8127     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8130     doc.ClearSelection2 True
8131     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8132     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8133     Set flangeEdges(0) = segment
8134     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8135     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8136     Set flangeEdges(1) = segment
8137     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8138     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8139     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8140     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8149     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8152     doc.ClearSelection2 True
8153     StartSketch "XY", Nothing, 0.0#
8154     p = LocalPoint(0.0#, 0.0#, 0.0#)
8155     q = LocalPoint(0.1#, 0.06#, 0.0#)
8156     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8157     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8159     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8160     EndEntity
8161     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8162     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8163     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8165     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8167     doc.SketchManager.InsertSketch True
8168     Set feature = NewestFeature()
8169     Remember "0", feature
8170     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8173     doc.ClearSelection2 True
8174     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8175     Remember "1", feature
8176     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8179     doc.ClearSelection2 True
8180     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8181     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8182     Set flangeEdges(0) = segment
8183     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8184     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8185     Set flangeEdges(1) = segment
8186     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8187     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8188     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8189     Remember "2", feature
End Sub

Private Sub Build53()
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
8225     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8228     doc.ClearSelection2 True
8229     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8230     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8231     Set flangeEdges(0) = segment
8232     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8233     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8234     Set flangeEdges(1) = segment
8235     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8236     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8237     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8238     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8247     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8250     doc.ClearSelection2 True
8251     StartSketch "XY", Nothing, 0.0#
8252     p = LocalPoint(0.0#, 0.0#, 0.0#)
8253     q = LocalPoint(0.1#, 0.06#, 0.0#)
8254     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8255     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8257     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8258     EndEntity
8259     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8260     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8261     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8263     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8265     doc.SketchManager.InsertSketch True
8266     Set feature = NewestFeature()
8267     Remember "0", feature
8268     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8271     doc.ClearSelection2 True
8272     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8273     Remember "1", feature
8274     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8277     doc.ClearSelection2 True
8278     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8279     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8280     Set flangeEdges(0) = segment
8281     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8282     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8283     Set flangeEdges(1) = segment
8284     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8285     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8286     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8287     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8296     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8299     doc.ClearSelection2 True
8300     StartSketch "XY", Nothing, 0.0#
8301     p = LocalPoint(0.0#, 0.0#, 0.0#)
8302     q = LocalPoint(0.1#, 0.06#, 0.0#)
8303     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8304     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8306     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8307     EndEntity
8308     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8309     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8310     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8312     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8314     doc.SketchManager.InsertSketch True
8315     Set feature = NewestFeature()
8316     Remember "0", feature
8317     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8320     doc.ClearSelection2 True
8321     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8322     Remember "1", feature
8323     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8326     doc.ClearSelection2 True
8327     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8328     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8329     Remember "2", feature
8330     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8333     doc.ClearSelection2 True
8334     p = Array(0.05#, 0.06#, 0.022#)
8335     p(2) = FlangeTop(p(2), 2, 1)
8336     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8337     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8346     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8347     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8349     doc.ClearSelection2 True
8350     StartSketch "XY", Nothing, 0.0#
8351     p = LocalPoint(0.0#, 0.0#, 0.0#)
8352     q = LocalPoint(0.1#, 0.06#, 0.0#)
8353     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8354     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8356     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8357     EndEntity
8358     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8359     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8360     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8362     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8364     doc.SketchManager.InsertSketch True
8365     Set feature = NewestFeature()
8366     Remember "0", feature
8367     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8368     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8370     doc.ClearSelection2 True
8371     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8372     Remember "1", feature
8373     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8376     doc.ClearSelection2 True
8377     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8378     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8379     Remember "2", feature
8380     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8383     doc.ClearSelection2 True
8384     p = Array(0.05#, 0.06#, 0.022#)
8385     p(2) = FlangeTop(p(2), 2, 1)
8386     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8387     Remember "3", feature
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
8408     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8411     doc.ClearSelection2 True
8412     StartSketch "XY", Nothing, 0.0#
8413     p = LocalPoint(0.0#, 0.0#, 0.0#)
8414     q = LocalPoint(0.1#, 0.06#, 0.0#)
8415     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8416     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8418     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8419     EndEntity
8420     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8421     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8422     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8424     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8426     doc.SketchManager.InsertSketch True
8427     Set feature = NewestFeature()
8428     Remember "0", feature
8429     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8432     doc.ClearSelection2 True
8433     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8434     Remember "1", feature
8435     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8438     doc.ClearSelection2 True
8439     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8440     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8441     Remember "2", feature
8442     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8445     doc.ClearSelection2 True
8446     p = Array(0.05#, 0.06#, 0.022#)
8447     p(2) = FlangeTop(p(2), 2, 1)
8448     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8449     Remember "3", feature
End Sub

Private Sub Build61()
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
8485     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8488     doc.ClearSelection2 True
8489     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8490     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8491     Remember "2", feature
8492     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8493     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8495     doc.ClearSelection2 True
8496     p = Array(0.05#, 0.06#, 0.022#)
8497     p(2) = FlangeTop(p(2), 2, 1)
8498     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8499     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8508     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8511     doc.ClearSelection2 True
8512     StartSketch "XY", Nothing, 0.0#
8513     p = LocalPoint(0.0#, 0.0#, 0.0#)
8514     q = LocalPoint(0.1#, 0.06#, 0.0#)
8515     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8516     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8518     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8519     EndEntity
8520     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8521     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8522     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8524     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8526     doc.SketchManager.InsertSketch True
8527     Set feature = NewestFeature()
8528     Remember "0", feature
8529     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8530     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8532     doc.ClearSelection2 True
8533     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8534     Remember "1", feature
8535     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8538     doc.ClearSelection2 True
8539     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8540     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8541     Set flangeEdges(0) = segment
8542     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8543     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8544     Set flangeEdges(1) = segment
8545     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8546     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8547     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8548     Remember "2", feature
8549     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8552     doc.ClearSelection2 True
8553     Set feature = FoldedFlatPattern()
8554     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8563     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8564     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8566     doc.ClearSelection2 True
8567     StartSketch "XY", Nothing, 0.0#
8568     p = LocalPoint(0.0#, 0.0#, 0.0#)
8569     q = LocalPoint(0.1#, 0.06#, 0.0#)
8570     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8571     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8573     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8574     EndEntity
8575     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8576     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8577     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8579     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8581     doc.SketchManager.InsertSketch True
8582     Set feature = NewestFeature()
8583     Remember "0", feature
8584     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8587     doc.ClearSelection2 True
8588     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8589     Remember "1", feature
8590     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8591     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8593     doc.ClearSelection2 True
8594     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8595     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8596     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8605     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8608     doc.ClearSelection2 True
8609     StartSketch "XY", Nothing, 0.0#
8610     p = LocalPoint(0.0#, 0.0#, 0.0#)
8611     q = LocalPoint(0.1#, 0.06#, 0.0#)
8612     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8613     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8615     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8616     EndEntity
8617     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8618     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8619     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8621     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8623     doc.SketchManager.InsertSketch True
8624     Set feature = NewestFeature()
8625     Remember "0", feature
8626     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8629     doc.ClearSelection2 True
8630     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8631     Remember "1", feature
8632     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8633     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8635     doc.ClearSelection2 True
8636     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8637     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8638     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8647     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8650     doc.ClearSelection2 True
8651     StartSketch "XY", Nothing, 0.0#
8652     p = LocalPoint(0.0#, 0.0#, 0.0#)
8653     q = LocalPoint(0.1#, 0.06#, 0.0#)
8654     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8655     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8657     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8658     EndEntity
8659     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8660     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8661     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8663     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8665     doc.SketchManager.InsertSketch True
8666     Set feature = NewestFeature()
8667     Remember "0", feature
8668     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8671     doc.ClearSelection2 True
8672     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8673     Remember "1", feature
8674     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8677     doc.ClearSelection2 True
8678     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8679     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8680     Remember "2", feature
End Sub

Private Sub Build66()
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
8716     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8719     doc.ClearSelection2 True
8720     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8721     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8722     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8730     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8733     doc.ClearSelection2 True
8734     StartSketch "XY", Nothing, 0.0#
8735     p = LocalPoint(0.0#, 0.0#, 0.0#)
8736     q = LocalPoint(0.1#, 0.06#, 0.0#)
8737     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8738     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8740     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8741     EndEntity
8742     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8743     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8744     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8746     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8748     doc.SketchManager.InsertSketch True
8749     Set feature = NewestFeature()
8750     Remember "0", feature
8751     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8754     doc.ClearSelection2 True
8755     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8756     Remember "1", feature
8757     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8760     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8762     doc.ClearSelection2 True
8763     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8764     Set feature = BreakCornerFeature(0.003#)
8765     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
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
8800     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8803     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8805     doc.ClearSelection2 True
8806     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8807     Set feature = BreakCornerFeature(0.005#)
8808     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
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
8843     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8846     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8848     doc.ClearSelection2 True
8849     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8850     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8851     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8852     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8853     Set feature = BreakCornerFeature(0.003#)
8854     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8863     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8866     doc.ClearSelection2 True
8867     StartSketch "XY", Nothing, 0.0#
8868     p = LocalPoint(0.0#, 0.0#, 0.0#)
8869     q = LocalPoint(0.1#, 0.06#, 0.0#)
8870     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8871     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8873     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8874     EndEntity
8875     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8876     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8877     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8879     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8881     doc.SketchManager.InsertSketch True
8882     Set feature = NewestFeature()
8883     Remember "0", feature
8884     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8887     doc.ClearSelection2 True
8888     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8889     Remember "1", feature
8890     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8893     doc.ClearSelection2 True
8894     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8895     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8897     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8898     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8909     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8912     doc.ClearSelection2 True
8913     StartSketch "XY", Nothing, 0.0#
8914     p = LocalPoint(0.0#, 0.0#, 0.0#)
8915     q = LocalPoint(0.1#, 0.06#, 0.0#)
8916     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8917     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8919     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8920     EndEntity
8921     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8922     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8923     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8925     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8927     doc.SketchManager.InsertSketch True
8928     Set feature = NewestFeature()
8929     Remember "0", feature
8930     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8933     doc.ClearSelection2 True
8934     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8935     Remember "1", feature
8936     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8939     doc.ClearSelection2 True
8940     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8941     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8943     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8944     Remember "hole", feature
8945     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8948     doc.ClearSelection2 True
8949     Set axis1 = WorldAxis(1, 0, 0)
8950     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8952     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8954     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8956     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8957     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8959     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8961     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8962     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8973     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8976     doc.ClearSelection2 True
8977     StartSketch "XY", Nothing, 0.0#
8978     p = LocalPoint(0.0#, 0.0#, 0.0#)
8979     q = LocalPoint(0.1#, 0.06#, 0.0#)
8980     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8981     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8983     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8984     EndEntity
8985     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8986     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8987     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8991     doc.SketchManager.InsertSketch True
8992     Set feature = NewestFeature()
8993     Remember "0", feature
8994     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8997     doc.ClearSelection2 True
8998     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8999     Remember "1", feature
9000     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9003     doc.ClearSelection2 True
9004     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9005     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9007     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9008     Remember "hole", feature
9009     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9012     doc.ClearSelection2 True
9013     Set axis1 = WorldAxis(1, 0, 0)
9014     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9016     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9018     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9020     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9021     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9023     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9025     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9026     Remember "pattern", feature
9027     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9030     doc.ClearSelection2 True
9031     Set feature = ReferencePlane("YZ", 0.05#)
9032     Remember "4", feature
9033     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9034     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9036     doc.ClearSelection2 True
9037     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9039     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9041     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9042     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9044     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9045     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9047     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9049     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9050     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9061     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9064     doc.ClearSelection2 True
9065     StartSketch "XY", Nothing, 0.0#
9066     p = LocalPoint(0.0#, 0.0#, 0.0#)
9067     q = LocalPoint(0.1#, 0.06#, 0.0#)
9068     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9069     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9071     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9072     EndEntity
9073     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9074     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9075     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9077     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9079     doc.SketchManager.InsertSketch True
9080     Set feature = NewestFeature()
9081     Remember "0", feature
9082     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9083     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9085     doc.ClearSelection2 True
9086     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9087     Remember "1", feature
9088     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9091     doc.ClearSelection2 True
9092     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9093     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9095     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9096     Remember "hole", feature
9097     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9100     doc.ClearSelection2 True
9101     Set axis1 = WorldAxis(1, 0, 0)
9102     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9104     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9106     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9108     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9109     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9111     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9113     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9114     Remember "pattern", feature
9115     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9118     doc.ClearSelection2 True
9119     Set feature = ReferencePlane("YZ", 0.05#)
9120     Remember "4", feature
9121     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9124     doc.ClearSelection2 True
9125     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9127     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9129     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9130     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9132     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9133     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9135     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9137     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9138     Remember "5", feature
9139     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9142     doc.ClearSelection2 True
9143     Set feature = FoldedFlatPattern()
9144     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
9150     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9153     doc.ClearSelection2 True
9154     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9155     Set feature = InsertComponent("P01a", "block", transform, True)
9156     Remember "0", feature
9157     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9160     doc.ClearSelection2 True
9161     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9162     Set feature = InsertComponent("P02a", "ring", transform, False)
9163     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9169     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9172     doc.ClearSelection2 True
9173     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9174     Set feature = InsertComponent("P01a", "block", transform, True)
9175     Remember "0", feature
9176     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9179     doc.ClearSelection2 True
9180     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9181     Set feature = InsertComponent("P02a", "ring", transform, False)
9182     Remember "1", feature
9183     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9184     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9186     doc.ClearSelection2 True
9187     Set feature = components("block")
9188     Ground feature, False
9189     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9195     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9198     doc.ClearSelection2 True
9199     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9200     Set feature = InsertComponent("P01a", "block", transform, True)
9201     Remember "0", feature
9202     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9205     doc.ClearSelection2 True
9206     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9207     Set feature = InsertComponent("P02a", "ring", transform, False)
9208     Remember "1", feature
9209     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9212     doc.ClearSelection2 True
9213     Set feature = components("ring")
9214     Ground feature, True
9215     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
9221     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9224     doc.ClearSelection2 True
9225     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9226     Set feature = InsertComponent("P01a", "block", transform, True)
9227     Remember "0", feature
9228     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9231     doc.ClearSelection2 True
9232     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9233     Set feature = InsertComponent("P02a", "ring", transform, False)
9234     Remember "1", feature
9235     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9238     doc.ClearSelection2 True
9239     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9241     feature.Visible = 0
9242     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9248     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9251     doc.ClearSelection2 True
9252     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9253     Set feature = InsertComponent("P01a", "block", transform, True)
9254     Remember "0", feature
9255     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9258     doc.ClearSelection2 True
9259     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9260     Set feature = InsertComponent("P02a", "ring", transform, False)
9261     Remember "1", feature
9262     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9265     doc.ClearSelection2 True
9266     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9268     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9269     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
9275     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9278     doc.ClearSelection2 True
9279     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9280     Set feature = InsertComponent("P01a", "block", transform, True)
9281     Remember "0", feature
9282     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9283     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9285     doc.ClearSelection2 True
9286     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9287     Set feature = InsertComponent("P02a", "ring", transform, False)
9288     Remember "1", feature
9289     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9292     doc.ClearSelection2 True
9293     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9295     doc.ClearSelection2 True
9296     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9297     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9298     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9299     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9305     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9308     doc.ClearSelection2 True
9309     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9310     Set feature = InsertComponent("P01a", "block", transform, True)
9311     Remember "0", feature
9312     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9315     doc.ClearSelection2 True
9316     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9317     Set feature = InsertComponent("P02a", "ring", transform, False)
9318     Remember "1", feature
9319     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9322     doc.ClearSelection2 True
9323     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9325     doc.ClearSelection2 True
9326     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9327     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9328     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9329     Remember "2", feature
End Sub

Private Sub Build81()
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
9349     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9350     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9352     doc.ClearSelection2 True
9353     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9355     doc.ClearSelection2 True
9356     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9357     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9358     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9359     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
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
9379     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9382     doc.ClearSelection2 True
9383     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9385     doc.ClearSelection2 True
9386     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9387     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9388     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9389     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9395     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9398     doc.ClearSelection2 True
9399     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9400     Set feature = InsertComponent("P01a", "block", transform, True)
9401     Remember "0", feature
9402     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9403     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9405     doc.ClearSelection2 True
9406     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9407     Set feature = InsertComponent("P02a", "ring", transform, False)
9408     Remember "1", feature
9409     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9412     doc.ClearSelection2 True
9413     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9415     doc.ClearSelection2 True
9416     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9417     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9418     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9419     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
9425     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9426     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9428     doc.ClearSelection2 True
9429     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9430     Set feature = InsertComponent("P01a", "block", transform, True)
9431     Remember "0", feature
9432     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9433     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9435     doc.ClearSelection2 True
9436     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9437     Set feature = InsertComponent("P02a", "ring", transform, False)
9438     Remember "1", feature
9439     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9440     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9442     doc.ClearSelection2 True
9443     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9445     doc.ClearSelection2 True
9446     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9447     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9448     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9449     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9455     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9456     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9458     doc.ClearSelection2 True
9459     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9460     Set feature = InsertComponent("P03a", "P03a", transform, True)
9461     Remember "0", feature
9462     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9465     doc.ClearSelection2 True
9466     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9467     Set feature = InsertComponent("P16a", "P16a", transform, False)
9468     Remember "1", feature
9469     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9472     doc.ClearSelection2 True
9473     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9475     doc.ClearSelection2 True
9476     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9477     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9478     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9479     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9481     doc.ClearSelection2 True
9482     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9483     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9484     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9485     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9491     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9494     doc.ClearSelection2 True
9495     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9496     Set feature = InsertComponent("P03a", "P03a", transform, True)
9497     Remember "0", feature
9498     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9501     doc.ClearSelection2 True
9502     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9503     Set feature = InsertComponent("P16a", "P16a", transform, False)
9504     Remember "1", feature
9505     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9508     doc.ClearSelection2 True
9509     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9511     doc.ClearSelection2 True
9512     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9513     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9514     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9515     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9517     doc.ClearSelection2 True
9518     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9519     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9520     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9521     Remember "2", feature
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
9533     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9536     doc.ClearSelection2 True
9537     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9538     Set feature = InsertComponent("P01a", "P01a", transform, True)
9539     Remember "0", feature
9540     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9543     doc.ClearSelection2 True
9544     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9545     Set feature = InsertComponent("P16a", "P16a", transform, False)
9546     Remember "1", feature
9547     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9548     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9550     doc.ClearSelection2 True
9551     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9552     tangentTry = 0
9553     tangentAlign = 1
9554     tangentLog = ""
9555     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9557         doc.ClearSelection2 True
9558         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9559         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9560         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9561         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9562         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9563         If tangentOk Then Exit Do
9564         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9565         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9567         doc.EditUndo2 1
9568         tangentAlign = 1 - tangentAlign
9569         tangentTry = tangentTry + 1
    Loop
9571     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9572     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9573     Remember "2", feature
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
9585     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9586     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9588     doc.ClearSelection2 True
9589     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9590     Set feature = InsertComponent("P01a", "P01a", transform, True)
9591     Remember "0", feature
9592     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9595     doc.ClearSelection2 True
9596     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9597     Set feature = InsertComponent("P16a", "P16a", transform, False)
9598     Remember "1", feature
9599     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9602     doc.ClearSelection2 True
9603     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9604     tangentTry = 0
9605     tangentAlign = 0
9606     tangentLog = ""
9607     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9609         doc.ClearSelection2 True
9610         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9611         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9612         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9613         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9614         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9615         If tangentOk Then Exit Do
9616         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9617         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9619         doc.EditUndo2 1
9620         tangentAlign = 1 - tangentAlign
9621         tangentTry = tangentTry + 1
    Loop
9623     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9624     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9625     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9634     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9637     doc.ClearSelection2 True
9638     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9639     Set feature = InsertComponent("P01a", "block", transform, True)
9640     Remember "0", feature
9641     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9644     doc.ClearSelection2 True
9645     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9646     Set feature = InsertComponent("P02a", "ring", transform, False)
9647     Remember "1", feature
9648     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9651     doc.ClearSelection2 True
9652     Set axis1 = WorldAxis(1, 0, 0)
9653     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9655     doc.ClearSelection2 True
9656     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9658     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9660     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9662     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9664     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9666     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9668     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9669     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9678     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9679     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9681     doc.ClearSelection2 True
9682     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9683     Set feature = InsertComponent("P01a", "block", transform, True)
9684     Remember "0", feature
9685     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9688     doc.ClearSelection2 True
9689     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9690     Set feature = InsertComponent("P02a", "ring", transform, False)
9691     Remember "1", feature
9692     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9695     doc.ClearSelection2 True
9696     Set axis1 = WorldAxis(1, 0, 0)
9697     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9699     doc.ClearSelection2 True
9700     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9702     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9704     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9706     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9708     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9710     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9712     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9713     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9719     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9722     doc.ClearSelection2 True
9723     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9724     Set feature = InsertComponent("P01a", "block", transform, True)
9725     Remember "0", feature
9726     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9727     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9729     doc.ClearSelection2 True
9730     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9731     Set feature = InsertComponent("P02a", "ring", transform, False)
9732     Remember "1", feature
9733     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9736     doc.ClearSelection2 True
9737     AddConfigurationState "second", Array("ring"), "master"
9738     Set feature = lastFeature
9739     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9745     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9748     doc.ClearSelection2 True
9749     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9750     Set feature = InsertComponent("P01a", "block", transform, True)
9751     Remember "0", feature
9752     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9755     doc.ClearSelection2 True
9756     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9757     Set feature = InsertComponent("P02a", "ring", transform, False)
9758     Remember "1", feature
9759     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9762     doc.ClearSelection2 True
9763     AddConfigurationState "second", Array("ring"), "second"
9764     Set feature = lastFeature
9765     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9771     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9774     doc.ClearSelection2 True
9775     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9776     Set feature = InsertComponent("P01a", "block", transform, True)
9777     Remember "0", feature
9778     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9781     doc.ClearSelection2 True
9782     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9783     Set feature = InsertComponent("P02a", "ring", transform, False)
9784     Remember "1", feature
9785     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9788     doc.ClearSelection2 True
9789     AddDisplayStateState "View1", Array("ring"), "Default"
9790     Set feature = lastFeature
9791     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9797     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9800     doc.ClearSelection2 True
9801     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9802     Set feature = InsertComponent("P01a", "block", transform, True)
9803     Remember "0", feature
9804     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9807     doc.ClearSelection2 True
9808     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9809     Set feature = InsertComponent("P02a", "ring", transform, False)
9810     Remember "1", feature
9811     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9814     doc.ClearSelection2 True
9815     AddDisplayStateState "View1", Array("ring"), "View1"
9816     Set feature = lastFeature
9817     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9824     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9825     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9827     doc.ClearSelection2 True
9828     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9829     Set feature = InsertComponent("P01a", "block", transform, True)
9830     Remember "0", feature
9831     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9834     doc.ClearSelection2 True
9835     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9836     Set feature = InsertComponent("P02a", "ring", transform, False)
9837     Remember "1", feature
9838     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9839     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9841     doc.ClearSelection2 True
9842     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9844     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9846     doc.GraphicsRedraw2
9847     Set feature = lastFeature
9848     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9855     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9858     doc.ClearSelection2 True
9859     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9860     Set feature = InsertComponent("P01a", "block", transform, True)
9861     Remember "0", feature
9862     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9865     doc.ClearSelection2 True
9866     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9867     Set feature = InsertComponent("P02a", "ring", transform, False)
9868     Remember "1", feature
9869     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9872     doc.ClearSelection2 True
9873     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9875     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9877     doc.GraphicsRedraw2
9878     Set feature = lastFeature
9879     Remember "2", feature
End Sub

Private Sub Build97()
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
9905     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9908     doc.ClearSelection2 True
9909     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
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
9922     VerifyProfilePlane
9923     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9924     ProfileCentre p
9925     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9926     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9928     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9929     EndEntity
9930     Require segment, "Sketch entity creation failed"
9931     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9932     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9934     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9936     doc.SketchManager.InsertSketch True
9937     Set feature = NewestFeature()
9938     Remember "profile", feature
9939     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9942     doc.ClearSelection2 True
9943     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9945     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9946     Set feature = Ref("curve")
9947     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9949     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9950     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9957     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9960     doc.ClearSelection2 True
9961     StartSketch "XZ", Nothing, 0.0#
9962     p = LocalPoint(0.0#, 0.0#, 0.0#)
9963     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9964     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9966     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9967     EndEntity
9968     Require segment, "Sketch entity creation failed"
9969     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9971     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9973     doc.SketchManager.InsertSketch True
9974     Set feature = NewestFeature()
9975     Remember "axis_circle", feature
9976     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9977     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9979     doc.ClearSelection2 True
9980     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9981     Remember "curve", feature
9982     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9985     doc.ClearSelection2 True
9986     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9987     Remember "profile_plane", feature
9988     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9991     doc.ClearSelection2 True
9992     StartSketchOnFeature Ref("profile_plane")
9993     VerifyProfilePlane
9994     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
9995     ProfileCentre p
9996     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9997     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9999     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10000     EndEntity
10001     Require segment, "Sketch entity creation failed"
10002     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10003     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10005     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10007     doc.SketchManager.InsertSketch True
10008     Set feature = NewestFeature()
10009     Remember "profile", feature
10010     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10013     doc.ClearSelection2 True
10014     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10016     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10017     Set feature = Ref("curve")
10018     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10020     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10021     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10028     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10029     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10031     doc.ClearSelection2 True
10032     StartSketch "XZ", Nothing, 0.0#
10033     p = LocalPoint(0.0#, 0.0#, 0.0#)
10034     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10035     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10037     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10038     EndEntity
10039     Require segment, "Sketch entity creation failed"
10040     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10042     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10044     doc.SketchManager.InsertSketch True
10045     Set feature = NewestFeature()
10046     Remember "axis_circle", feature
10047     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10048     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10050     doc.ClearSelection2 True
10051     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10052     Remember "curve", feature
10053     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10056     doc.ClearSelection2 True
10057     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10058     Remember "profile_plane", feature
10059     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10062     doc.ClearSelection2 True
10063     StartSketchOnFeature Ref("profile_plane")
10064     VerifyProfilePlane
10065     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10066     ProfileCentre p
10067     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10068     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10070     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10071     EndEntity
10072     Require segment, "Sketch entity creation failed"
10073     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10074     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10076     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10078     doc.SketchManager.InsertSketch True
10079     Set feature = NewestFeature()
10080     Remember "profile", feature
10081     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10082     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10084     doc.ClearSelection2 True
10085     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10087     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10088     Set feature = Ref("curve")
10089     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10091     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10092     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10099     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10102     doc.ClearSelection2 True
10103     StartSketch "XZ", Nothing, 0.0#
10104     p = LocalPoint(0.0#, 0.0#, 0.0#)
10105     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10106     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10108     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10109     EndEntity
10110     Require segment, "Sketch entity creation failed"
10111     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10113     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10115     doc.SketchManager.InsertSketch True
10116     Set feature = NewestFeature()
10117     Remember "axis_circle", feature
10118     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10121     doc.ClearSelection2 True
10122     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10123     Remember "curve", feature
10124     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10125     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10127     doc.ClearSelection2 True
10128     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10129     Remember "profile_plane", feature
10130     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10133     doc.ClearSelection2 True
10134     StartSketchOnFeature Ref("profile_plane")
10135     VerifyProfilePlane
10136     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10137     ProfileCentre p
10138     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10139     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10141     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10142     EndEntity
10143     Require segment, "Sketch entity creation failed"
10144     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10145     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10147     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10149     doc.SketchManager.InsertSketch True
10150     Set feature = NewestFeature()
10151     Remember "profile", feature
10152     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10153     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10155     doc.ClearSelection2 True
10156     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10158     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10159     Set feature = Ref("curve")
10160     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10162     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10163     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10170     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10173     doc.ClearSelection2 True
10174     StartSketch "XZ", Nothing, 0.0#
10175     p = LocalPoint(0.0#, 0.0#, 0.0#)
10176     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10177     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10179     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10180     EndEntity
10181     Require segment, "Sketch entity creation failed"
10182     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10184     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10186     doc.SketchManager.InsertSketch True
10187     Set feature = NewestFeature()
10188     Remember "axis_circle", feature
10189     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10192     doc.ClearSelection2 True
10193     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10194     Remember "curve", feature
10195     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10198     doc.ClearSelection2 True
10199     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10200     Remember "profile_plane", feature
10201     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10204     doc.ClearSelection2 True
10205     StartSketchOnFeature Ref("profile_plane")
10206     VerifyProfilePlane
10207     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10208     ProfileCentre p
10209     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10210     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10212     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10213     EndEntity
10214     Require segment, "Sketch entity creation failed"
10215     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10216     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10218     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10220     doc.SketchManager.InsertSketch True
10221     Set feature = NewestFeature()
10222     Remember "profile", feature
10223     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10226     doc.ClearSelection2 True
10227     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10229     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10230     Set feature = Ref("curve")
10231     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10233     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10234     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10241     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10244     doc.ClearSelection2 True
10245     StartSketch "XZ", Nothing, 0.0#
10246     p = LocalPoint(0.0#, 0.0#, 0.0#)
10247     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10248     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10250     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10251     EndEntity
10252     Require segment, "Sketch entity creation failed"
10253     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10255     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10257     doc.SketchManager.InsertSketch True
10258     Set feature = NewestFeature()
10259     Remember "axis_circle", feature
10260     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10263     doc.ClearSelection2 True
10264     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10265     Remember "curve", feature
10266     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10267     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10269     doc.ClearSelection2 True
10270     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10271     Remember "profile_plane", feature
10272     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10275     doc.ClearSelection2 True
10276     StartSketchOnFeature Ref("profile_plane")
10277     VerifyProfilePlane
10278     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10279     ProfileCentre p
10280     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10281     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10283     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10284     EndEntity
10285     Require segment, "Sketch entity creation failed"
10286     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10287     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10289     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10291     doc.SketchManager.InsertSketch True
10292     Set feature = NewestFeature()
10293     Remember "profile", feature
10294     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10297     doc.ClearSelection2 True
10298     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10300     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10301     Set feature = Ref("curve")
10302     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10304     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10305     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10312     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10315     doc.ClearSelection2 True
10316     StartSketch "XZ", Nothing, 0.0#
10317     p = LocalPoint(0.0#, 0.0#, 0.0#)
10318     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10319     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10321     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10322     EndEntity
10323     Require segment, "Sketch entity creation failed"
10324     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10326     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10328     doc.SketchManager.InsertSketch True
10329     Set feature = NewestFeature()
10330     Remember "axis_circle", feature
10331     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10334     doc.ClearSelection2 True
10335     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10336     Remember "curve", feature
10337     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10340     doc.ClearSelection2 True
10341     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10342     Remember "profile_plane", feature
10343     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10346     doc.ClearSelection2 True
10347     StartSketchOnFeature Ref("profile_plane")
10348     VerifyProfilePlane
10349     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10350     ProfileCentre p
10351     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10352     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10354     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10355     EndEntity
10356     Require segment, "Sketch entity creation failed"
10357     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10358     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10360     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10362     doc.SketchManager.InsertSketch True
10363     Set feature = NewestFeature()
10364     Remember "profile", feature
10365     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10368     doc.ClearSelection2 True
10369     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10371     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10372     Set feature = Ref("curve")
10373     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10375     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10376     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10383     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10386     doc.ClearSelection2 True
10387     StartSketch "XZ", Nothing, 0.0#
10388     p = LocalPoint(0.0#, 0.0#, 0.0#)
10389     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10390     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10392     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10393     EndEntity
10394     Require segment, "Sketch entity creation failed"
10395     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10397     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10399     doc.SketchManager.InsertSketch True
10400     Set feature = NewestFeature()
10401     Remember "axis_circle", feature
10402     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10403     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10405     doc.ClearSelection2 True
10406     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10407     Remember "curve", feature
10408     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10411     doc.ClearSelection2 True
10412     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10413     Remember "profile_plane", feature
10414     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10415     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10417     doc.ClearSelection2 True
10418     StartSketchOnFeature Ref("profile_plane")
10419     VerifyProfilePlane
10420     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10421     ProfileCentre p
10422     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10423     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10425     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10426     EndEntity
10427     Require segment, "Sketch entity creation failed"
10428     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10429     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10431     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10433     doc.SketchManager.InsertSketch True
10434     Set feature = NewestFeature()
10435     Remember "profile", feature
10436     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10439     doc.ClearSelection2 True
10440     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10442     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10443     Set feature = Ref("curve")
10444     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10446     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10447     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10456     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10459     doc.ClearSelection2 True
10460     StartSketch "XZ", Nothing, 0.0#
10461     p = LocalPoint(0.0#, 0.0#, 0.0#)
10462     q = LocalPoint(0.04#, 0.0#, 0.0#)
10463     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10464     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10466     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10467     EndEntity
10468     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10470     segment.ConstructionGeometry = False
10471     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10472     p = LocalPoint(0.04#, 0.0#, 0.0#)
10473     q = LocalPoint(0.04#, 0.0#, 0.005#)
10474     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10475     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10477     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10478     EndEntity
10479     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10481     segment.ConstructionGeometry = False
10482     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10483     p = LocalPoint(0.04#, 0.0#, 0.005#)
10484     q = LocalPoint(0.005#, 0.0#, 0.005#)
10485     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10486     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10488     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10489     EndEntity
10490     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10492     segment.ConstructionGeometry = False
10493     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10494     p = LocalPoint(0.005#, 0.0#, 0.005#)
10495     q = LocalPoint(0.005#, 0.0#, 0.03#)
10496     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10497     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10499     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10500     EndEntity
10501     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10503     segment.ConstructionGeometry = False
10504     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10505     p = LocalPoint(0.005#, 0.0#, 0.03#)
10506     q = LocalPoint(0.0#, 0.0#, 0.03#)
10507     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10508     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10510     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10511     EndEntity
10512     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10514     segment.ConstructionGeometry = False
10515     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10516     p = LocalPoint(0.0#, 0.0#, 0.03#)
10517     q = LocalPoint(0.0#, 0.0#, 0.0#)
10518     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10519     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10521     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10522     EndEntity
10523     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10525     segment.ConstructionGeometry = False
10526     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10528     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10530     doc.SketchManager.InsertSketch True
10531     Set feature = NewestFeature()
10532     Remember "0", feature
10533     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10536     doc.ClearSelection2 True
10537     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10539     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10541     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10542     Remember "1", feature
10543     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10546     doc.ClearSelection2 True
10547     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10548     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10550     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10551     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10556     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10559     doc.ClearSelection2 True
10560     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10561     Set feature = doc
10562     Remember "0", feature
End Sub
