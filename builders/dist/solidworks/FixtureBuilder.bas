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

Private Function VariableFilletCandidate(ByVal edge As Object, ByVal radii As Variant, ByVal straight As Long) As Object
    ' Round 11 probe candidates for P04d/e (the VARIABLE_FILLET_CANDIDATES of the Python twin). Every route of the rounds 3-8 died at
    ' ISimpleFilletFeatureData2.AccessSelections on SolidWorks 2026; these avoid it, or call it on the feature's own data.
    Dim filletData As Object, feature As Object, afterData As Object, edgeArray(0) As Object, edgeList As Variant
    Dim options As Long, count As Long, accessed As Boolean, modified As Boolean, chosen As String, failure As String, failureNumber As Long
    Dim startRadius As Double, endRadius As Double, typeText As String
3377     chosen = probeCandidate
3378     startRadius = radii(LBound(radii)): endRadius = radii(LBound(radii) + 1)
3379     callInputs = "candidate=" & chosen & " radii(m) start,end=" & NumberList(Array(startRadius, endRadius))
3380     Set edgeArray(0) = edge
3381     edgeList = edgeArray
3382     If chosen = "fillet3-no-uniform-flag" Or chosen = "featurefillet-newer-api" Then
        ' Options Propagate|AttachEdges|KeepFeatures (193): UniformRadius (2, in the doc example route) is for constant radii.
3384         options = 1 Or 64 Or 128 Or straight
3385         Pick edge, False, 1
3386         callInputs = callInputs & " options=" & CStr(options) & " R1(m)=" & NumberList(Array(startRadius))
3387         If chosen = "fillet3-no-uniform-flag" Then
    stepLabel = currentIdentity & ": FeatureFillet3"
3389             Set feature = doc.FeatureManager.FeatureFillet3(options, startRadius, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
        Else
    stepLabel = currentIdentity & ": FeatureFillet"
3392             Set feature = doc.FeatureManager.FeatureFillet(options, startRadius, 1, 0, radii, Empty, Empty)
        End If
3394         probeNote = chosen & ": options " & CStr(options) & ", Ftyp VariableRadius, " & IIf(feature Is Nothing, "no feature", "a feature")
3395         Set VariableFilletCandidate = feature
3396         Exit Function
    End If
3398     If chosen = "featuredata-no-access" Then
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3400         Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3401         If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3403         If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
    stepLabel = currentIdentity & ": IsMultipleRadius"
3405         filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": DefaultRadius"
3407         filletData.DefaultRadius = startRadius
    stepLabel = currentIdentity & ": Edges"
3409         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3411         count = filletData.FilletItemsCount
3412         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " after Edges, no AccessSelections"
3413         If count <> 2 Then Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge without AccessSelections; two end-vertex items expected (" & callInputs & ")"
3414         AssignFilletRadii filletData, edge, startRadius, endRadius
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3416         Set feature = doc.FeatureManager.CreateFeature(filletData)
3417         probeNote = "featuredata-no-access: " & callInputs
3418         Set VariableFilletCandidate = feature
3419         Exit Function
    End If
    ' constant-then-modify[-access]: the constant fillet that works on this revision, edited into a variable radius one.
3422     Pick edge, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3424     Set feature = doc.FeatureManager.FeatureFillet3(195, startRadius, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
3425     If feature Is Nothing Then Err.Raise 5, , "The constant fillet that the edit starts from returned no feature" & SelectionSummary()
    stepLabel = currentIdentity & ": GetDefinition"
3427     Set filletData = feature.GetDefinition()
3428     If filletData Is Nothing Then Err.Raise 5, , "IFeature.GetDefinition of the constant fillet returned nothing: " & callInputs
3429     If Right$(chosen, 7) = "-access" Then
3430         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3432         accessed = filletData.AccessSelections(doc, Nothing)
3433         failureNumber = Err.Number
3434         failure = Err.Description
3435         Err.Clear
3436         On Error GoTo 0
3437         If failureNumber <> 0 Then Err.Raise 5, , "ISimpleFilletFeatureData2.AccessSelections on the constant fillet failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ (" & callInputs & ")"
3438         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    End If
    stepLabel = currentIdentity & ": Initialize"
3441     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) on the constant fillet returned False: " & callInputs
    stepLabel = currentIdentity & ": IsMultipleRadius"
3443     filletData.IsMultipleRadius = True
    stepLabel = currentIdentity & ": DefaultRadius"
3445     filletData.DefaultRadius = startRadius
    stepLabel = currentIdentity & ": FilletItemsCount"
3447     count = filletData.FilletItemsCount
3448     callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " after Initialize(VariableRadius)"
3449     If count = 2 Then
3450         AssignFilletRadii filletData, edge, startRadius, endRadius
    Else
3452         callInputs = callInputs & " (vertex radii not set: two end-vertex items expected)"
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
3455     modified = feature.ModifyDefinition(filletData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3457     If accessed Then filletData.ReleaseSelectionAccess
3458     If Not modified Then Err.Raise 5, , "IFeature.ModifyDefinition returned False: " & callInputs
    stepLabel = currentIdentity & ": GetDefinition"
3460     Set afterData = feature.GetDefinition()
3461     typeText = "no definition"
    stepLabel = currentIdentity & ": Type"
3463     If Not afterData Is Nothing Then typeText = CStr(afterData.Type)
3464     probeNote = chosen & ": " & callInputs & "; Type after modify=" & typeText
3465     Set VariableFilletCandidate = feature
End Function

Private Sub AssignFilletRadii(ByVal filletData As Object, ByVal edge As Object, ByVal startRadius As Double, ByVal endRadius As Double)
    ' SetRadius on the two end-vertex fillet items; the item to vertex mapping is checked, never assumed.
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadii(1) As Double, matched As Long, k As Long, index As Long
    Dim assigned(1) As Boolean, failure As String
    stepLabel = currentIdentity & ": GetStartVertex"
3473     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3475     Set ends(1) = edge.GetEndVertex()
3476     endRadii(0) = startRadius: endRadii(1) = endRadius
    stepLabel = currentIdentity & ": FilletItemsCount"
3478     For index = 0 To filletData.FilletItemsCount - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3480         Set filletItem = filletData.GetFilletItemAtIndex(index)
3481         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3482         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3484         point = filletItem.GetPoint()
3485         failure = Err.Description
3486         If Err.Number <> 0 Then point = Empty
3487         Err.Clear
3488         On Error GoTo 0
3489         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3490         matched = -1
3491         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3493             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3495         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3496         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3497         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3499         filletData.SetRadius filletItem, endRadii(matched)
    Next index
3501     callInputs = callInputs & "; radii set start,end=" & NumberList(Array(startRadius, endRadius))
End Sub

Private Function YesNo(ByVal value As Boolean) As String
3505     If value Then
3506         YesNo = "True"
    Else
3508         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3517     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3519     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3521     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3522     If selected Or after = before + 1 Then
3523         If Not selected Then
3524             RecordMitigation "feature-select2-false-but-selected", True, True
3525             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3527         Exit Sub
    End If
3529     If Len(byNameType) > 0 Then
3530         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3532         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3534         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3535             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3536             Exit Sub
        End If
    End If
3539     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Function SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3545     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3546     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3548         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3550         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3552         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3553         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3554         If grew = 1 Then
3555             If i > 0 Then
3556                 RecordMitigation "start-point-select-type", True, True
3557                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3559             SelectStartPoint = CStr(kinds(i))
3560             Exit Function
        End If
    Next i
3563     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Function

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3569     If candidate Is Nothing Then
3570         Set made = NewestFeature()
    Else
3572         Set made = candidate
    End If
3574     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3576     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3578     shown = made.Name
3579     For Each piece In Split(LCase$(wanted), "|")
3580         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3582     If shown = beforeName Or Not found Then
3583         stepLabel = currentIdentity & ": " & apiName
3584         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3586     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3591     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3593     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3597     If returned Then Exit Sub
3598     RecordMitigation "variable-helix-call-returned-false", False, True
3599     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean, ByVal regionCount As Long)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3607     Set helixData = helix.GetDefinition()
3608     If helixData Is Nothing Then
3609         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3610         Exit Sub
    End If
3612     pitchCount = "n/a"
3613     If wantVariable Then
3614         pitchCount = "unreadable"
3615         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3617         pitchCount = CStr(helixData.PitchCount)
3618         If Err.Number <> 0 Then pitchCount = "unreadable"
3619         Err.Clear
3620         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3623     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3625     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3630     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3631     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3633         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3635     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3637         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3639     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3641         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3643     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3644     If wantVariable And IsNumeric(pitchCount) Then
3645         If CLng(pitchCount) <> regionCount Then problems = problems & "; PitchCount " & pitchCount & ", expected " & CStr(regionCount) & " regions"
    End If
3647     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3654     doc.ClearSelection2 True
3655     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3656     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3658     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3659     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3660     HelixReadBack made, expected, label, False, 0
3661     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Round 10 candidates: HeightAndPitch with each region's
    ' cumulative height (the mean pitch of a region times its revolutions), or PitchAndRevolution with its revolutions; the sketch
    ' selected by Select2 or by name.
    Dim beforeName As String, candidate As Object, made As Object, i As Long, chosen As String, defined As Long, byHeight As Boolean
    Dim total As Double, argument As Double
3670     chosen = probeCandidate
3671     If Left$(chosen, 17) = "modify-definition" Then
3672         Set BuildVariableHelix = ModifiedHelix(sketchFeature, reverse, clockwise, startAngle, regions, label, chosen)
3673         Exit Function
    End If
3675     If Not IsVariableCandidate(chosen) Then chosen = "height-pitch-cumulative-height"
3676     byHeight = (Left$(chosen, 12) = "height-pitch")
3677     If byHeight Then defined = swHelixDefinedBy_HeightAndPitch Else defined = swHelixDefinedBy_PitchAndRevolution
    stepLabel = currentIdentity & ": ClearSelection2"
3679     doc.ClearSelection2 True
3680     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3681     beforeName = NewestName()
3682     If IsVariableCandidate(probeCandidate) Then probeNote = chosen & ": Helixdef " & CStr(defined) & ", region argument " & IIf(byHeight, "cumulative height", "revolutions")
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3684     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, defined, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3686     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3687     For i = 1 To (UBound(regions) + 1) \ 3 - 1
3688         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3689         If byHeight Then argument = total Else argument = regions(3 * i)
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3691         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(argument, regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3694     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3695     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3696     HelixReadBack made, Array(-1#, -1#, -1#), label, True, (UBound(regions) + 1) \ 3
3697     Set BuildVariableHelix = made
End Function

Private Function ModifiedHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String, ByVal chosen As String) As Object
    ' Round 11: a constant helix (InsertHelix), then IHelixFeatureData.VariablePitch = True and the regions set by SetRegionParameterAtIndex
    ' (Revolution, Pitch, Diameter; the -height candidate sets Height, the cumulative height, instead of Revolution), InsertRecord /
    ' AddLastRecord for a missing record, IFeature.ModifyDefinition. regions = Array(revolutions, pitch, diameter, ...) per region, metres.
    Dim beforeName As String, made As Object, helixData As Object, shown As Object, i As Long, count As Long, regionCount As Long, byHeight As Boolean
    Dim total As Double, notes As String, status As Long, added As Boolean, modified As Boolean, heights() As Double, lastRevolutions As Double
3706     regionCount = (UBound(regions) + 1) \ 3
3707     lastRevolutions = regions(3 * (regionCount - 1))
3708     byHeight = (Right$(chosen, 7) = "-height")
3709     ReDim heights(regionCount - 1)
3710     For i = 1 To regionCount - 1
3711         total = total + (regions(3 * (i - 1) + 1) + regions(3 * i + 1)) / 2# * (regions(3 * i) - regions(3 * (i - 1)))
3712         heights(i) = total
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
3715     doc.ClearSelection2 True
3716     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3717     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3719     doc.InsertHelix reverse, clockwise, False, False, swHelixDefinedBy_PitchAndRevolution, regions(1) * lastRevolutions, regions(1), lastRevolutions, 0#, startAngle
3720     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
    stepLabel = currentIdentity & ": GetDefinition"
3722     Set helixData = made.GetDefinition()
3723     Require helixData, "The helix definition is unavailable (IFeature.GetDefinition returned nothing)"
    stepLabel = currentIdentity & ": VariablePitch"
3725     helixData.VariablePitch = True
    stepLabel = currentIdentity & ": PitchCount"
3727     notes = "PitchCount after VariablePitch=True is " & CStr(helixData.PitchCount)
3728     For i = 0 To regionCount - 1
    stepLabel = currentIdentity & ": PitchCount"
3730         If i >= helixData.PitchCount Then
    stepLabel = currentIdentity & ": InsertRecord"
3732             added = helixData.InsertRecord(i)
3733             If added Then
3734                 notes = notes & "; record " & CStr(i) & " added by InsertRecord"
            Else
    stepLabel = currentIdentity & ": AddLastRecord"
3737                 added = helixData.AddLastRecord(Array(regions(3 * i), regions(3 * i + 1), heights(i), regions(3 * i + 2)))
3738                 notes = notes & "; record " & CStr(i) & " added by AddLastRecord: " & YesNo(added)
            End If
        End If
3741         If byHeight Then
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3743             status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Height, heights(i))
        Else
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3746             status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Revolution, regions(3 * i))
        End If
3748         If status <> 0 Then notes = notes & "; SetRegionParameterAtIndex(" & CStr(i) & ", region parameter) returned " & CStr(status)
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3750         status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Pitch, regions(3 * i + 1))
3751         If status <> 0 Then notes = notes & "; SetRegionParameterAtIndex(" & CStr(i) & ", pitch) returned " & CStr(status)
    stepLabel = currentIdentity & ": SetRegionParameterAtIndex"
3753         status = helixData.SetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Diameter, regions(3 * i + 2))
3754         If status <> 0 Then notes = notes & "; SetRegionParameterAtIndex(" & CStr(i) & ", diameter) returned " & CStr(status)
    Next i
    stepLabel = currentIdentity & ": ModifyDefinition"
3757     modified = made.ModifyDefinition(helixData, doc, Nothing)
3758     notes = notes & "; ModifyDefinition returned " & YesNo(modified)
3759     probeNote = chosen & ": " & notes
3760     AppendLog currentFolder, currentIdentity, "helix", 0, 0, chosen & ": " & notes
    stepLabel = currentIdentity & ": GetDefinition"
3762     Set shown = made.GetDefinition()
3763     Require shown, "The helix definition is unavailable after ModifyDefinition"
    stepLabel = currentIdentity & ": PitchCount"
3765     count = shown.PitchCount
3766     On Error Resume Next
3767     For i = 0 To count - 1
    stepLabel = currentIdentity & ": GetRegionParameterAtIndex"
3769         AppendLog currentFolder, currentIdentity, "helix region", 0, 0, "region " & CStr(i) & ": revolution " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Revolution))) & _
            ", pitch " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Pitch) * 1000#)) & " mm, height " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Height) * 1000#)) & _
            " mm, diameter " & NumberList(Array(shown.GetRegionParameterAtIndex(i, swVariablePitchHelixRegionParameter_Diameter) * 1000#)) & " mm"
3772         Err.Clear
    Next i
3774     On Error GoTo 0
3775     HelixReadBack made, Array(-1#, -1#, -1#), label, True, regionCount
3776     Set ModifiedHelix = made
End Function

Private Function IsVariableCandidate(ByVal itemName As String) As Boolean
    ' The probe candidates of the variable-pitch helix (the plane candidates share a recipe with it, W01h).
3781     IsVariableCandidate = (itemName = "modify-definition-revolution" Or itemName = "modify-definition-height" Or itemName = "height-pitch-cumulative-height" Or itemName = "revolution-pitch-revolutions")
End Function

Private Sub CurveStart(ByVal curveFeature As Object)
    ' The start point and unit tangent (metres) of a helix or spiral, evaluated on the curve SolidWorks built: the feature's
    ' IReferenceCurve, its first edge's ICurve at the start parameter (ICurve.GetEndParams, ICurve.Evaluate2 with one derivative).
    Dim reference As Object, firstEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double
    Dim closedFlag As Boolean, periodicFlag As Boolean, values As Variant, length As Double, i As Long, first As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3790     Set reference = curveFeature.GetSpecificFeature2()
3791     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3793     Set firstEdge = reference.GetFirstSegment()
3794     Require firstEdge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
    stepLabel = currentIdentity & ": GetCurve"
3796     Set curveObject = firstEdge.GetCurve()
3797     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3799     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3801     values = curveObject.Evaluate2(startParameter, 1)
3802     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing"
3803     first = LBound(values)
3804     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned " & CStr(UBound(values) - first + 1) & " values at the start parameter, expected the point and its first derivative"
3805     For i = 0 To 2
3806         helixStart(i) = CDbl(values(first + i))
3807         helixTangent(i) = CDbl(values(first + 3 + i))
    Next i
3809     length = Sqr(helixTangent(0) ^ 2 + helixTangent(1) ^ 2 + helixTangent(2) ^ 2)
3810     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no tangent at its start parameter"
3811     For i = 0 To 2
3812         helixTangent(i) = helixTangent(i) / length
    Next i
3814     helixStartKnown = True
End Sub

Private Function CurveEdge(ByVal curveFeature As Object, ByVal wantLast As Boolean) As Object
    ' The first edge of a helix or spiral, or its last (IReferenceCurve.GetFirstSegment, then GetNextSegment up to GetSegmentCount).
    Dim reference As Object, edge As Object, count As Long, i As Long
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3821     Set reference = curveFeature.GetSpecificFeature2()
3822     Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetFirstSegment"
3824     Set edge = reference.GetFirstSegment()
3825     Require edge, "The helix has no first segment (IReferenceCurve.GetFirstSegment returned nothing)"
3826     If wantLast Then
    stepLabel = currentIdentity & ": GetSegmentCount"
3828         count = reference.GetSegmentCount()
3829         For i = 2 To count
    stepLabel = currentIdentity & ": GetNextSegment"
3831             Set edge = reference.GetNextSegment()
3832             Require edge, "The helix has no segment " & CStr(i) & " (IReferenceCurve.GetNextSegment returned nothing)"
        Next i
    End If
3835     Set CurveEdge = edge
End Function

Private Sub CurveEnd(ByVal curveFeature As Object)
    ' The end point and unit tangent (metres) of the last segment of a helix or spiral, at its end parameter. Not fatal when unavailable.
    Dim lastEdge As Object, curveObject As Object, startParameter As Double, endParameter As Double, closedFlag As Boolean, periodicFlag As Boolean
    Dim values As Variant, length As Double, i As Long, first As Long
3842     helixEndKnown = False
3843     On Error GoTo Unavailable
3844     Set lastEdge = CurveEdge(curveFeature, True)
    stepLabel = currentIdentity & ": GetCurve"
3846     Set curveObject = lastEdge.GetCurve()
3847     Require curveObject, "The helix edge has no curve (IEdge.GetCurve returned nothing)"
    stepLabel = currentIdentity & ": GetEndParams"
3849     curveObject.GetEndParams startParameter, endParameter, closedFlag, periodicFlag
    stepLabel = currentIdentity & ": Evaluate2"
3851     values = curveObject.Evaluate2(endParameter, 1)
3852     If Not IsArray(values) Then Err.Raise 5, , "ICurve.Evaluate2 returned nothing at the end parameter"
3853     first = LBound(values)
3854     If UBound(values) - first < 5 Then Err.Raise 5, , "ICurve.Evaluate2 returned too few values at the end parameter"
3855     For i = 0 To 2
3856         helixEnd(i) = CDbl(values(first + i))
3857         helixEndTangent(i) = CDbl(values(first + 3 + i))
    Next i
3859     length = Sqr(helixEndTangent(0) ^ 2 + helixEndTangent(1) ^ 2 + helixEndTangent(2) ^ 2)
3860     If length < 0.000000000001 Then Err.Raise 5, , "The helix has no usable tangent at its end parameter"
3861     For i = 0 To 2
3862         helixEndTangent(i) = helixEndTangent(i) / length
    Next i
3864     helixEndKnown = True
3865     Exit Sub
Unavailable:
3867     helixEndKnown = False
3868     AppendLog currentFolder, currentIdentity, "helix end", 0, 0, "the curve end is unavailable (" & Err.Description & ")"
End Sub

Private Function SelectEdgeVertex(ByVal curveFeature As Object, ByVal wantEnd As Boolean) As String
    ' The start vertex of the first edge, or the end vertex of the last edge, selected by object (IVertex.Select4, mark 1): no view ray,
    ' so it cannot pick the other end of a helix that stands over its start.
    Dim edge As Object, vertex As Object, selectData As Object, before As Long
3875     Set edge = CurveEdge(curveFeature, wantEnd)
3876     If wantEnd Then
    stepLabel = currentIdentity & ": GetEndVertex"
3878         Set vertex = edge.GetEndVertex()
    Else
    stepLabel = currentIdentity & ": GetStartVertex"
3881         Set vertex = edge.GetStartVertex()
    End If
3883     Require vertex, "The helix edge has no vertex at that end"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3885     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3887     selectData.Mark = 1
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3889     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3891     vertex.Select4 True, selectData
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3893     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The vertex of the helix could not be selected" & SelectionSummary()
3894     If wantEnd Then
3895         SelectEdgeVertex = "end vertex of the curve edge selected by object"
    Else
3897         SelectEdgeVertex = "start vertex of the curve edge selected by object"
    End If
End Function

Private Sub SelectSweepPath(ByVal curveFeature As Object)
    ' The helix as the sweep path (mark 4): the feature (as before), by name (SelectByID2 REFERENCECURVES), or every edge segment. Round 11:
    ' the sweep of W01b followed half a turn of four; the mode is the part of the probe candidate after the plus sign.
    Dim mode As String, before As Long, reference As Object, edge As Object, selectData As Object, count As Long, i As Long
3905     If IsPlaneCandidate(probeCandidate) And InStr(probeCandidate, "+") > 0 Then mode = Mid$(probeCandidate, InStr(probeCandidate, "+") + 1)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3907     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3908     If mode = "path-by-name" Then
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3910         doc.Extension.SelectByID2 curveFeature.Name, "REFERENCECURVES", 0#, 0#, 0#, True, 4, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3912         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The sweep path " & curveFeature.Name & " could not be selected by name" & SelectionSummary()
3913         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, "the helix selected by name"
    ElseIf mode = "path-segments" Then
    stepLabel = currentIdentity & ": GetSpecificFeature2"
3916         Set reference = curveFeature.GetSpecificFeature2()
3917         Require reference, "The helix feature has no reference curve (GetSpecificFeature2 returned nothing)"
    stepLabel = currentIdentity & ": GetSegmentCount"
3919         count = reference.GetSegmentCount()
3920         If count < 1 Then count = 1
    stepLabel = currentIdentity & ": GetFirstSegment"
3922         Set edge = reference.GetFirstSegment()
3923         For i = 1 To count
3924             Require edge, "The helix has no segment " & CStr(i)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3926             Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3928             selectData.Mark = 4
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3930             edge.Select4 True, selectData
    stepLabel = currentIdentity & ": GetNextSegment"
3932             If i < count Then Set edge = reference.GetNextSegment()
        Next i
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3935         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + count Then Err.Raise 5, , "The " & CStr(count) & " edge segments of the sweep path could not all be selected" & SelectionSummary()
3936         AppendLog currentFolder, currentIdentity, "sweep path", 0, 0, CStr(count) & " edge segment(s) of the helix selected"
    Else
3938         SelectFeature curveFeature, True, 4, "Sweep path", "REFERENCECURVES"
    End If
End Sub

Private Function IsPlaneCandidate(ByVal itemName As String) As Boolean
3943     IsPlaneCandidate = (itemName = "edge-start-vertex" Or itemName = "edge-start-vertex+path-segments" Or itemName = "edge-start-vertex+path-by-name" Or itemName = "curve-start-vertex" Or itemName = "edge-end-vertex" Or itemName = "origin-on-curve")
End Function

Private Function SelectSketchPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As String
    ' A 3D sketch point at the helix start, selected as the plane's second reference.
    Dim sketchFeature As Object, before As Long, madePoint As Object
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3950     doc.SketchManager.Insert3DSketch True
3951     callInputs = "coordinates(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z)
3952     BeginEntity
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
3954     Set madePoint = doc.SketchManager.CreatePoint(x, y, z)
3955     EndEntity
3956     Require madePoint, "Sketch point creation failed"
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3958     doc.SketchManager.Insert3DSketch True
3959     Set sketchFeature = NewestFeature()
3960     Require sketchFeature, "The 3D sketch of the start point was not created"
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3962     before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3964     doc.Extension.SelectByID2 "Point1@" & sketchFeature.Name, "EXTSKETCHPOINT", x, y, z, True, 1, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3966     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> before + 1 Then Err.Raise 5, , "The 3D sketch point of " & sketchFeature.Name & " could not be selected" & SelectionSummary()
    stepLabel = currentIdentity & ": Name"
3968     SelectSketchPoint = "start point selected as EXTSKETCHPOINT on the 3D sketch " & sketchFeature.Name
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve at its START, read from the curve (the recipe's point is only the expectation: when
    ' SolidWorks starts the helix elsewhere, the plane and the profile circle follow SolidWorks). Round 10 candidates: the start point
    ' selected at the curve's evaluated start, the helix alone with OriginOnCurve, a 3D sketch point at the start.
    Dim beforeName As String, made As Object, summary As String, chosen As String, first As Long, second As Long, how As String, note As String
3976     CurveStart curveFeature
3977     note = ""
3978     If Sqr((helixStart(0) - x) ^ 2 + (helixStart(1) - y) ^ 2 + (helixStart(2) - z) ^ 2) > 0.000001 Then note = "; SolidWorks starts the curve elsewhere, the plane and the profile circle use its start"
3979     AppendLog currentFolder, currentIdentity, "helix start", 0, 0, "curve start (mm) = " & NumberList(Array(helixStart(0) * 1000#, helixStart(1) * 1000#, helixStart(2) * 1000#)) & _
        "; tangent = " & NumberList(Array(helixTangent(0), helixTangent(1), helixTangent(2))) & "; the recipe expected " & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & note
3981     CurveEnd curveFeature
3982     chosen = probeCandidate
3983     If InStr(chosen, "+") > 0 Then chosen = Left$(chosen, InStr(chosen, "+") - 1)
3984     If chosen <> "origin-on-curve" And chosen <> "3d-sketch-point" And chosen <> "curve-start-vertex" And chosen <> "edge-end-vertex" And chosen <> "edge-start-vertex" Then chosen = "curve-start-vertex"
    stepLabel = currentIdentity & ": ClearSelection2"
3986     doc.ClearSelection2 True
3987     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3988     first = swRefPlaneReferenceConstraint_Perpendicular
3989     second = swRefPlaneReferenceConstraint_Coincident
3990     If chosen = "origin-on-curve" Then
3991         first = swRefPlaneReferenceConstraint_Perpendicular Or swRefPlaneReferenceConstraint_OptionOriginOnCurve
3992         second = 0
3993         how = "the helix only, constraint " & CStr(first)
    ElseIf chosen = "3d-sketch-point" Then
3995         how = SelectSketchPoint(helixStart(0), helixStart(1), helixStart(2))
    ElseIf chosen = "edge-start-vertex" Or chosen = "edge-end-vertex" Then
3997         how = SelectEdgeVertex(curveFeature, (chosen = "edge-end-vertex"))
    Else
3999         how = "start point selected as " & SelectStartPoint(helixStart(0), helixStart(1), helixStart(2))
    End If
4001     AppendLog currentFolder, currentIdentity, "plane", 0, 0, chosen & ": " & how
4002     If IsPlaneCandidate(probeCandidate) Then probeNote = probeCandidate & ": " & how
4003     summary = SelectionSummary()
4004     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
4006     Set made = doc.FeatureManager.InsertRefPlane(first, 0#, second, 0#, 0, 0#)
4007     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
4008     Set PlaneNormalToCurve = made
End Function

Private Function ProfileStartLocal(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' The circle centre of a profile on the plane normal to a helix: the helix start SolidWorks built, not the recipe's expected point.
4013     If helixStartKnown Then
4014         ProfileStartLocal = LocalPoint(helixStart(0), helixStart(1), helixStart(2))
    Else
4016         ProfileStartLocal = LocalPoint(x, y, z)
    End If
End Function

Private Sub VerifyProfilePlane()
    ' The sketch plane must contain the helix start and be perpendicular to the helix there (1e-6 m, 1e-4 rad), by the sketch's own
    ' ModelToSketchTransform: the sketch z of the start is 0 and the sketch normal (column 3 of the rotation) is the helix tangent.
    Dim matrix As Variant, localValues As Variant, first As Long, dotValue As Double, angle As Double, farValues As Variant, farAngle As Double, i As Long
4024     If Not helixStartKnown Then Exit Sub
    stepLabel = currentIdentity & ": ModelToSketchTransform"
4026     matrix = TransformValues(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
4027     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The profile plane transform is unusable, so the plane could not be checked against the helix start"
4028     localValues = MatrixPoint(matrix, helixStart(0), helixStart(1), helixStart(2))
4029     first = LBound(matrix)
4030     dotValue = Abs(CDbl(matrix(first + 2)) * helixTangent(0) + CDbl(matrix(first + 5)) * helixTangent(1) + CDbl(matrix(first + 8)) * helixTangent(2))
4031     If dotValue > 1# Then dotValue = 1#
4032     If dotValue < 0.000000000001 Then
4033         angle = 1.5707963267949
    Else
4035         angle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
    End If
4037     AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix start in the sketch (m) = " & NumberList(Array(CDbl(localValues(0)), CDbl(localValues(1)), CDbl(localValues(2)))) & _
        "; the plane normal is " & NumberList(Array(angle)) & " rad off the helix tangent"
4039     If Abs(CDbl(localValues(2))) > 0.000001 And helixEndKnown Then
        ' Round 11 (field, W01a/c/d/e/g): the plane went through the curve END (SolidWorks picked the far vertex). A whole number of turns has the
        ' same tangent there, so the plane is still a valid profile plane: put the circle where the plane is, and sweep from there.
4042         farValues = MatrixPoint(matrix, helixEnd(0), helixEnd(1), helixEnd(2))
4043         dotValue = Abs(CDbl(matrix(first + 2)) * helixEndTangent(0) + CDbl(matrix(first + 5)) * helixEndTangent(1) + CDbl(matrix(first + 8)) * helixEndTangent(2))
4044         If dotValue > 1# Then dotValue = 1#
4045         If dotValue < 0.000000000001 Then
4046             farAngle = 1.5707963267949
        Else
4048             farAngle = Atn(Sqr(1# - dotValue * dotValue) / dotValue)
        End If
4050         AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "helix END in the sketch (m) = " & NumberList(Array(CDbl(farValues(0)), CDbl(farValues(1)), CDbl(farValues(2)))) & _
            "; the plane normal is " & NumberList(Array(farAngle)) & " rad off the tangent there"
4052         If Abs(CDbl(farValues(2))) <= 0.000001 Then
4053             RecordMitigation "profile-plane-through-curve-end", True, True
4054             fallbackSuccesses("profile-plane-through-curve-end") = fallbackSuccesses("profile-plane-through-curve-end") + 1
4055             For i = 0 To 2
4056                 helixStart(i) = helixEnd(i)
4057                 helixTangent(i) = helixEndTangent(i)
            Next i
4059             localValues = farValues
4060             angle = farAngle
4061             AppendLog currentFolder, currentIdentity, "profile plane", 0, 0, "the plane passes through the curve END, so the profile circle goes there"
        End If
    End If
4064     If Abs(CDbl(localValues(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(localValues(2)))) & " m at the helix start"
4065     If angle > 0.0001 Then Err.Raise 5, , "The profile plane is not perpendicular to the helix: its normal is " & NumberList(Array(angle)) & " rad off the helix tangent at the start"
End Sub

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
4071     doc.ClearSelection2 True
4072     sketchPlane = "on_plane"
4073     Require planeFeature, "Profile plane was not built"
4074     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4076     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
4078     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
4083     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
4084     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
4085     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
4092     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
4094     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
4096     Set centrePoint = circleSegment.GetCenterPoint2()
4097     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4099     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4101     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4103     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4105     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
4107     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
4108     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
4110     doc.SketchAddConstraints "sgATPIERCE"
4111     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
4112     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
4114     doc.ClearSelection2 True
4115     Exit Sub
Skipped:
4117     reason = Err.Description
4118     On Error Resume Next
4119     RecordMitigation "pierce-relation-skipped", True, True
4120     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
4121     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
4123     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
4127     Select Case index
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
4239     Select Case index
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
4351     Select Case index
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
4363     Select Case index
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
4475     checkFailures = ""
4476     checkReport = ""
4477     Select Case index
        Case 0
4479             ExpectVolume 6000.0#
4480             ExpectBound 0, -1, -10.0#
4481             ExpectBound 1, -1, -15.0#
4482             ExpectBound 2, -1, 0.0#
4483             ExpectBound 0, 1, 10.0#
4484             ExpectBound 1, 1, 15.0#
4485             ExpectBound 2, 1, 10.0#
        Case 1
4487             ExpectVolume 7200.0#
4488             ExpectBound 0, -1, -10.0#
4489             ExpectBound 1, -1, -15.0#
4490             ExpectBound 2, -1, 0.0#
4491             ExpectBound 0, 1, 10.0#
4492             ExpectBound 1, 1, 15.0#
4493             ExpectBound 2, 1, 12.0#
        Case 2
4495             ExpectVolume 62831.85#
4496             ExpectBound 0, -1, -30.0#
4497             ExpectBound 1, -1, -30.0#
4498             ExpectBound 2, -1, 0.0#
4499             ExpectBound 0, 1, 30.0#
4500             ExpectBound 1, 1, 30.0#
4501             ExpectBound 2, 1, 40.0#
        Case 3
4503             ExpectVolume 47123.89#
4504             ExpectBound 2, -1, 0.0#
4505             ExpectBound 2, 1, 40.0#
        Case 4
4507             ExpectVolume 5803.65#
4508             ExpectBound 0, -1, -10.0#
4509             ExpectBound 1, -1, -15.0#
4510             ExpectBound 2, -1, 0.0#
4511             ExpectBound 0, 1, 10.0#
4512             ExpectBound 1, 1, 15.0#
4513             ExpectBound 2, 1, 10.0#
        Case 5
4515             ExpectVolume 5671.7#
4516             ExpectBound 0, -1, -10.0#
4517             ExpectBound 1, -1, -15.0#
4518             ExpectBound 2, -1, 0.0#
4519             ExpectBound 0, 1, 10.0#
4520             ExpectBound 1, 1, 15.0#
4521             ExpectBound 2, 1, 10.0#
        Case 6
4523             ExpectVolume 5991.42#
4524             ExpectBound 0, -1, -10.0#
4525             ExpectBound 1, -1, -15.0#
4526             ExpectBound 2, -1, 0.0#
4527             ExpectBound 0, 1, 10.0#
4528             ExpectBound 1, 1, 15.0#
4529             ExpectBound 2, 1, 10.0#
        Case 7
4531             ExpectVolume 5980.69#
4532             ExpectBound 0, -1, -10.0#
4533             ExpectBound 1, -1, -15.0#
4534             ExpectBound 2, -1, 0.0#
4535             ExpectBound 0, 1, 10.0#
4536             ExpectBound 1, 1, 15.0#
4537             ExpectBound 2, 1, 10.0#
        Case 8
4539             ExpectVolume 5982.83#
4540             ExpectBound 0, -1, -10.0#
4541             ExpectBound 1, -1, -15.0#
4542             ExpectBound 2, -1, 0.0#
4543             ExpectBound 0, 1, 10.0#
4544             ExpectBound 1, 1, 15.0#
4545             ExpectBound 2, 1, 10.0#
        Case 9
4547             ExpectBound 0, -1, -10.0#
4548             ExpectBound 1, -1, -15.0#
4549             ExpectBound 2, -1, 0.0#
4550             ExpectBound 0, 1, 10.0#
4551             ExpectBound 1, 1, 15.0#
4552             ExpectBound 2, 1, 10.0#
        Case 10
4554             ExpectBound 0, -1, -10.0#
4555             ExpectBound 1, -1, -15.0#
4556             ExpectBound 2, -1, 0.0#
4557             ExpectBound 0, 1, 10.0#
4558             ExpectBound 1, 1, 15.0#
4559             ExpectBound 2, 1, 10.0#
        Case 11
4561             ExpectVolume 5990.0#
4562             ExpectBound 0, -1, -10.0#
4563             ExpectBound 1, -1, -15.0#
4564             ExpectBound 2, -1, 0.0#
4565             ExpectBound 0, 1, 10.0#
4566             ExpectBound 1, 1, 15.0#
4567             ExpectBound 2, 1, 10.0#
        Case 12
4569             ExpectVolume 5977.5#
4570             ExpectBound 0, -1, -10.0#
4571             ExpectBound 1, -1, -15.0#
4572             ExpectBound 2, -1, 0.0#
4573             ExpectBound 0, 1, 10.0#
4574             ExpectBound 1, 1, 15.0#
4575             ExpectBound 2, 1, 10.0#
        Case 13
4577             ExpectVolume 5980.0#
4578             ExpectBound 0, -1, -10.0#
4579             ExpectBound 1, -1, -15.0#
4580             ExpectBound 2, -1, 0.0#
4581             ExpectBound 0, 1, 10.0#
4582             ExpectBound 1, 1, 15.0#
4583             ExpectBound 2, 1, 10.0#
        Case 14
4585             ExpectVolume 5980.0#
4586             ExpectBound 0, -1, -10.0#
4587             ExpectBound 1, -1, -15.0#
4588             ExpectBound 2, -1, 0.0#
4589             ExpectBound 0, 1, 10.0#
4590             ExpectBound 1, 1, 15.0#
4591             ExpectBound 2, 1, 10.0#
        Case 15
4593             ExpectVolume 5976.91#
4594             ExpectBound 0, -1, -10.0#
4595             ExpectBound 1, -1, -15.0#
4596             ExpectBound 2, -1, 0.0#
4597             ExpectBound 0, 1, 10.0#
4598             ExpectBound 1, 1, 15.0#
4599             ExpectBound 2, 1, 10.0#
        Case 16
4601             ExpectVolume 5976.91#
4602             ExpectBound 0, -1, -10.0#
4603             ExpectBound 1, -1, -15.0#
4604             ExpectBound 2, -1, 0.0#
4605             ExpectBound 0, 1, 10.0#
4606             ExpectBound 1, 1, 15.0#
4607             ExpectBound 2, 1, 10.0#
        Case 17
4609             ExpectVolume 2098.5#
4610             ExpectBound 0, -1, -10.0#
4611             ExpectBound 1, -1, -15.0#
4612             ExpectBound 2, -1, 0.0#
4613             ExpectBound 0, 1, 10.0#
4614             ExpectBound 1, 1, 15.0#
4615             ExpectBound 2, 1, 10.0#
        Case 18
4617             ExpectVolume 2672.0#
4618             ExpectBound 0, -1, -10.0#
4619             ExpectBound 1, -1, -15.0#
4620             ExpectBound 2, -1, 0.0#
4621             ExpectBound 0, 1, 10.0#
4622             ExpectBound 1, 1, 15.0#
4623             ExpectBound 2, 1, 10.0#
        Case 19
4625             ExpectVolume 11623.01#
4626             ExpectBound 0, -1, 0.0#
4627             ExpectBound 1, -1, 0.0#
4628             ExpectBound 2, -1, 0.0#
4629             ExpectBound 0, 1, 60.0#
4630             ExpectBound 1, 1, 40.0#
4631             ExpectBound 2, 1, 5.0#
        Case 20
4633             ExpectVolume 11497.35#
4634             ExpectBound 0, -1, 0.0#
4635             ExpectBound 1, -1, 0.0#
4636             ExpectBound 2, -1, 0.0#
4637             ExpectBound 0, 1, 60.0#
4638             ExpectBound 1, 1, 40.0#
4639             ExpectBound 2, 1, 5.0#
        Case 21
4641             ExpectVolume 13288.94#
4642             ExpectBound 0, -1, -30.0#
4643             ExpectBound 1, -1, -30.0#
4644             ExpectBound 2, -1, 0.0#
4645             ExpectBound 0, 1, 30.0#
4646             ExpectBound 1, 1, 30.0#
4647             ExpectBound 2, 1, 5.0#
        Case 22
4649             ExpectVolume 13006.19#
4650             ExpectBound 0, -1, -30.0#
4651             ExpectBound 1, -1, -30.0#
4652             ExpectBound 2, -1, 0.0#
4653             ExpectBound 0, 1, 30.0#
4654             ExpectBound 1, 1, 30.0#
4655             ExpectBound 2, 1, 5.0#
        Case 23
4657             ExpectVolume 6250.0#
4658             ExpectBound 0, -1, -10.0#
4659             ExpectBound 1, -1, -20.0#
4660             ExpectBound 2, -1, 0.0#
4661             ExpectBound 0, 1, 10.0#
4662             ExpectBound 1, 1, 20.0#
4663             ExpectBound 2, 1, 10.0#
        Case 24
4665             ExpectVolume 6300.0#
4666             ExpectBound 0, -1, -10.0#
4667             ExpectBound 1, -1, -20.0#
4668             ExpectBound 2, -1, 0.0#
4669             ExpectBound 0, 1, 10.0#
4670             ExpectBound 1, 1, 20.0#
4671             ExpectBound 2, 1, 10.0#
        Case 25
4673             ExpectVolume 825.71#
        Case 26
4675             ExpectVolume 1290.17#
        Case 27
4677             ExpectBound 0, -1, -10.0#
4678             ExpectBound 1, -1, -10.0#
4679             ExpectBound 2, -1, 0.0#
4680             ExpectBound 0, 1, 10.0#
4681             ExpectBound 1, 1, 10.0#
4682             ExpectBound 2, 1, 30.0#
        Case 28
4684             ExpectBound 0, -1, -10.0#
4685             ExpectBound 1, -1, -10.0#
4686             ExpectBound 2, -1, 0.0#
4687             ExpectBound 0, 1, 10.0#
4688             ExpectBound 1, 1, 10.0#
4689             ExpectBound 2, 1, 40.0#
        Case 29
4691             ExpectVolume 6000.0#
4692             ExpectSize 0, 20.0#
4693             ExpectSize 1, 30.0#
4694             ExpectSize 2, 10.0#
        Case 30
4696             ExpectVolume 9375.0#
4697             ExpectSize 0, 25.0#
4698             ExpectSize 1, 30.0#
4699             ExpectSize 2, 12.5#
        Case 31
4701             ExpectVolume 392.7#
4702             ExpectBound 0, -1, -5.0#
4703             ExpectBound 1, -1, -5.0#
4704             ExpectBound 2, -1, 15.0#
4705             ExpectBound 0, 1, 5.0#
4706             ExpectBound 1, 1, 5.0#
4707             ExpectBound 2, 1, 20.0#
        Case 32
4709             ExpectVolume 392.7#
4710             ExpectBound 0, -1, -5.0#
4711             ExpectBound 1, -1, -5.0#
4712             ExpectBound 2, -1, 20.0#
4713             ExpectBound 0, 1, 5.0#
4714             ExpectBound 1, 1, 5.0#
4715             ExpectBound 2, 1, 25.0#
        Case 33
4717             ExpectVolume 299.43#
        Case 34
4719             ExpectVolume 318.09#
        Case 35
4721             ExpectVolume 6000.0#
4722             ExpectBound 0, -1, -10.0#
4723             ExpectBound 1, -1, -15.0#
4724             ExpectBound 2, -1, 0.0#
4725             ExpectBound 0, 1, 10.0#
4726             ExpectBound 1, 1, 15.0#
4727             ExpectBound 2, 1, 10.0#
        Case 36
4729             ExpectVolume 6000.0#
4730             ExpectBound 0, -1, -10.0#
4731             ExpectBound 1, -1, -15.0#
4732             ExpectBound 2, -1, 0.0#
4733             ExpectBound 0, 1, 10.0#
4734             ExpectBound 1, 1, 15.0#
4735             ExpectBound 2, 1, 10.0#
        Case 37
4737             ExpectVolume 392.7#
4738             ExpectSize 0, 5.0#
4739             ExpectSize 1, 5.0#
4740             ExpectSize 2, 20.0#
        Case 38
4742             ExpectVolume 12000.0#
4743             ExpectBound 0, -1, 0.0#
4744             ExpectBound 1, -1, 0.0#
4745             ExpectBound 2, -1, 0.0#
4746             ExpectBound 0, 1, 100.0#
4747             ExpectBound 1, 1, 60.0#
4748             ExpectBound 2, 1, 2.0#
4749             ExpectSheet "bend_radius", 1.0#
4750             ExpectSheet "k_factor", 0.44#
4751             ExpectSheet "thickness", 2.0#
        Case 39
4753             ExpectVolume 15000.0#
4754             ExpectBound 0, -1, 0.0#
4755             ExpectBound 1, -1, 0.0#
4756             ExpectBound 2, -1, 0.0#
4757             ExpectBound 0, 1, 100.0#
4758             ExpectBound 1, 1, 60.0#
4759             ExpectBound 2, 1, 2.5#
4760             ExpectSheet "bend_radius", 1.0#
4761             ExpectSheet "k_factor", 0.44#
4762             ExpectSheet "thickness", 2.5#
        Case 40
4764             ExpectVolume 15428.32#
4765             ExpectBound 0, -1, 0.0#
4766             ExpectBound 1, -1, 0.0#
4767             ExpectBound 2, -1, 0.0#
4768             ExpectBound 0, 1, 100.0#
4769             ExpectBound 2, 1, 20.0#
4770             ExpectSheet "bend_radius", 1.0#
4771             ExpectSheet "k_factor", 0.44#
4772             ExpectSheet "thickness", 2.0#
        Case 41
4774             ExpectVolume 16428.32#
4775             ExpectBound 0, -1, 0.0#
4776             ExpectBound 1, -1, 0.0#
4777             ExpectBound 2, -1, 0.0#
4778             ExpectBound 0, 1, 100.0#
4779             ExpectBound 2, 1, 25.0#
4780             ExpectSheet "bend_radius", 1.0#
4781             ExpectSheet "k_factor", 0.44#
4782             ExpectSheet "thickness", 2.0#
        Case 42
4784             ExpectSheet "bend_radius", 1.0#
4785             ExpectSheet "k_factor", 0.44#
4786             ExpectSheet "thickness", 2.0#
        Case 43
4788             ExpectSheet "bend_radius", 1.0#
4789             ExpectSheet "k_factor", 0.44#
4790             ExpectSheet "thickness", 2.0#
        Case 44
4792             ExpectSheet "bend_radius", 1.0#
4793             ExpectSheet "k_factor", 0.44#
4794             ExpectSheet "thickness", 2.0#
        Case 45
4796             ExpectBound 0, -1, 0.0#
4797             ExpectBound 1, -1, 0.0#
4798             ExpectBound 2, -1, 0.0#
4799             ExpectBound 0, 1, 100.0#
4800             ExpectBound 2, 1, 20.0#
4801             ExpectSheet "bend_radius", 1.0#
4802             ExpectSheet "k_factor", 0.44#
4803             ExpectSheet "thickness", 2.0#
        Case 46
4805             ExpectBound 0, -1, 0.0#
4806             ExpectBound 1, -1, 0.0#
4807             ExpectBound 2, -1, 0.0#
4808             ExpectBound 0, 1, 100.0#
4809             ExpectBound 2, 1, 20.0#
4810             ExpectSheet "bend_radius", 1.0#
4811             ExpectSheet "k_factor", 0.44#
4812             ExpectSheet "thickness", 2.0#
        Case 47
4814             ExpectVolume 15428.32#
4815             ExpectBound 0, -1, 0.0#
4816             ExpectBound 1, -1, 0.0#
4817             ExpectBound 2, -1, 0.0#
4818             ExpectBound 0, 1, 100.0#
4819             ExpectBound 2, 1, 20.0#
4820             ExpectSheet "bend_radius", 1.0#
4821             ExpectSheet "k_factor", 0.44#
4822             ExpectSheet "thickness", 2.0#
        Case 49
4824             ExpectBound 0, -1, 0.0#
4825             ExpectBound 1, -1, 0.0#
4826             ExpectBound 2, -1, 0.0#
4827             ExpectBound 2, 1, 20.0#
4828             ExpectSheet "bend_radius", 1.0#
4829             ExpectSheet "k_factor", 0.44#
4830             ExpectSheet "thickness", 2.0#
        Case 50
4832             ExpectBound 0, -1, 0.0#
4833             ExpectBound 1, -1, 0.0#
4834             ExpectBound 2, -1, 0.0#
4835             ExpectBound 2, 1, 20.0#
4836             ExpectSheet "bend_radius", 1.0#
4837             ExpectSheet "k_factor", 0.44#
4838             ExpectSheet "thickness", 2.0#
        Case 51
4840             ExpectBound 0, -1, 0.0#
4841             ExpectBound 1, -1, 0.0#
4842             ExpectBound 2, -1, 0.0#
4843             ExpectBound 2, 1, 20.0#
4844             ExpectSheet "bend_radius", 1.0#
4845             ExpectSheet "k_factor", 0.44#
4846             ExpectSheet "thickness", 2.0#
        Case 52
4848             ExpectBound 0, -1, 0.0#
4849             ExpectBound 1, -1, 0.0#
4850             ExpectBound 2, -1, 0.0#
4851             ExpectBound 2, 1, 20.0#
4852             ExpectSheet "bend_radius", 1.0#
4853             ExpectSheet "k_factor", 0.44#
4854             ExpectSheet "thickness", 2.0#
        Case 53
4856             ExpectBound 0, -1, 0.0#
4857             ExpectBound 1, -1, 0.0#
4858             ExpectBound 2, -1, 0.0#
4859             ExpectBound 2, 1, 20.0#
4860             ExpectSheet "bend_radius", 1.0#
4861             ExpectSheet "k_factor", 0.44#
4862             ExpectSheet "thickness", 2.0#
        Case 54
4864             ExpectBound 0, -1, 0.0#
4865             ExpectBound 1, -1, 0.0#
4866             ExpectBound 2, -1, 0.0#
4867             ExpectBound 2, 1, 20.0#
4868             ExpectSheet "bend_radius", 1.0#
4869             ExpectSheet "k_factor", 0.44#
4870             ExpectSheet "thickness", 2.0#
        Case 55
4872             ExpectVolume 16970.8#
4873             ExpectSheet "bend_radius", 1.0#
4874             ExpectSheet "k_factor", 0.44#
4875             ExpectSheet "thickness", 2.0#
        Case 56
4877             ExpectVolume 17027.88#
4878             ExpectSheet "bend_radius", 1.0#
4879             ExpectSheet "k_factor", 0.44#
4880             ExpectSheet "thickness", 2.0#
        Case 60
4882             ExpectVolume 16970.8#
4883             ExpectSheet "bend_radius", 1.0#
4884             ExpectSheet "k_factor", 0.44#
4885             ExpectSheet "thickness", 2.0#
        Case 61
4887             ExpectSheet "bend_radius", 1.0#
4888             ExpectSheet "k_factor", 0.44#
4889             ExpectSheet "thickness", 2.0#
        Case 62
4891             ExpectBound 0, -1, 0.0#
4892             ExpectBound 1, -1, 0.0#
4893             ExpectBound 2, -1, 0.0#
4894             ExpectBound 2, 1, 20.0#
4895             ExpectSheet "bend_radius", 1.0#
4896             ExpectSheet "k_factor", 0.44#
4897             ExpectSheet "thickness", 2.0#
        Case 63
4899             ExpectVolume 15428.32#
4900             ExpectSheet "bend_radius", 1.0#
4901             ExpectSheet "k_factor", 0.44#
4902             ExpectSheet "thickness", 2.0#
        Case 64
4904             ExpectVolume 15428.32#
4905             ExpectSheet "bend_radius", 1.0#
4906             ExpectSheet "k_factor", 0.44#
4907             ExpectSheet "thickness", 2.0#
        Case 65
4909             ExpectVolume 15428.32#
4910             ExpectSheet "bend_radius", 1.0#
4911             ExpectSheet "k_factor", 0.44#
4912             ExpectSheet "thickness", 2.0#
        Case 66
4914             ExpectVolume 15428.32#
4915             ExpectSheet "bend_radius", 1.0#
4916             ExpectSheet "k_factor", 0.44#
4917             ExpectSheet "thickness", 2.0#
        Case 67
4919             ExpectVolume 11996.14#
4920             ExpectBound 0, -1, 0.0#
4921             ExpectBound 1, -1, 0.0#
4922             ExpectBound 2, -1, 0.0#
4923             ExpectBound 0, 1, 100.0#
4924             ExpectBound 1, 1, 60.0#
4925             ExpectBound 2, 1, 2.0#
4926             ExpectSheet "bend_radius", 1.0#
4927             ExpectSheet "k_factor", 0.44#
4928             ExpectSheet "thickness", 2.0#
        Case 68
4930             ExpectVolume 11989.27#
4931             ExpectBound 0, -1, 0.0#
4932             ExpectBound 1, -1, 0.0#
4933             ExpectBound 2, -1, 0.0#
4934             ExpectBound 0, 1, 100.0#
4935             ExpectBound 1, 1, 60.0#
4936             ExpectBound 2, 1, 2.0#
4937             ExpectSheet "bend_radius", 1.0#
4938             ExpectSheet "k_factor", 0.44#
4939             ExpectSheet "thickness", 2.0#
        Case 69
4941             ExpectVolume 11984.55#
4942             ExpectBound 0, -1, 0.0#
4943             ExpectBound 1, -1, 0.0#
4944             ExpectBound 2, -1, 0.0#
4945             ExpectBound 0, 1, 100.0#
4946             ExpectBound 1, 1, 60.0#
4947             ExpectBound 2, 1, 2.0#
4948             ExpectSheet "bend_radius", 1.0#
4949             ExpectSheet "k_factor", 0.44#
4950             ExpectSheet "thickness", 2.0#
        Case 70
4952             ExpectVolume 11943.45#
4953             ExpectBound 0, -1, 0.0#
4954             ExpectBound 1, -1, 0.0#
4955             ExpectBound 2, -1, 0.0#
4956             ExpectBound 0, 1, 100.0#
4957             ExpectBound 1, 1, 60.0#
4958             ExpectBound 2, 1, 2.0#
4959             ExpectSheet "bend_radius", 1.0#
4960             ExpectSheet "k_factor", 0.44#
4961             ExpectSheet "thickness", 2.0#
        Case 71
4963             ExpectVolume 11830.35#
4964             ExpectBound 0, -1, 0.0#
4965             ExpectBound 1, -1, 0.0#
4966             ExpectBound 2, -1, 0.0#
4967             ExpectBound 0, 1, 100.0#
4968             ExpectBound 1, 1, 60.0#
4969             ExpectBound 2, 1, 2.0#
4970             ExpectSheet "bend_radius", 1.0#
4971             ExpectSheet "k_factor", 0.44#
4972             ExpectSheet "thickness", 2.0#
        Case 72
4974             ExpectVolume 11660.71#
4975             ExpectBound 0, -1, 0.0#
4976             ExpectBound 1, -1, 0.0#
4977             ExpectBound 2, -1, 0.0#
4978             ExpectBound 0, 1, 100.0#
4979             ExpectBound 1, 1, 60.0#
4980             ExpectBound 2, 1, 2.0#
4981             ExpectSheet "bend_radius", 1.0#
4982             ExpectSheet "k_factor", 0.44#
4983             ExpectSheet "thickness", 2.0#
        Case 73
4985             ExpectVolume 11660.71#
4986             ExpectBound 0, -1, 0.0#
4987             ExpectBound 1, -1, 0.0#
4988             ExpectBound 2, -1, 0.0#
4989             ExpectBound 0, 1, 100.0#
4990             ExpectBound 1, 1, 60.0#
4991             ExpectBound 2, 1, 2.0#
4992             ExpectSheet "bend_radius", 1.0#
4993             ExpectSheet "k_factor", 0.44#
4994             ExpectSheet "thickness", 2.0#
        Case 97
4996             ExpectVolume 792.06#
4997             ExpectBound 0, -1, -11.0#
4998             ExpectBound 1, -1, -0.997#
4999             ExpectBound 2, -1, -11.0#
5000             ExpectBound 0, 1, 11.0#
5001             ExpectBound 1, 1, 20.997#
5002             ExpectBound 2, 1, 11.0#
        Case 98
5004             ExpectVolume 792.06#
5005             ExpectBound 0, -1, -11.0#
5006             ExpectBound 1, -1, -20.997#
5007             ExpectBound 2, -1, -11.0#
5008             ExpectBound 0, 1, 11.0#
5009             ExpectBound 1, 1, 0.997#
5010             ExpectBound 2, 1, 11.0#
        Case 99
5012             ExpectVolume 792.06#
5013             ExpectBound 0, -1, -11.0#
5014             ExpectBound 1, -1, -0.997#
5015             ExpectBound 2, -1, -11.0#
5016             ExpectBound 0, 1, 11.0#
5017             ExpectBound 1, 1, 20.997#
5018             ExpectBound 2, 1, 11.0#
        Case 100
5020             ExpectVolume 792.06#
5021             ExpectBound 0, -1, -11.0#
5022             ExpectBound 1, -1, -0.997#
5023             ExpectBound 2, -1, -11.0#
5024             ExpectBound 0, 1, 11.0#
5025             ExpectBound 1, 1, 20.997#
5026             ExpectBound 2, 1, 11.0#
        Case 101
5028             ExpectVolume 792.06#
5029             ExpectBound 0, -1, -11.0#
5030             ExpectBound 1, -1, -0.997#
5031             ExpectBound 2, -1, -11.0#
5032             ExpectBound 0, 1, 11.0#
5033             ExpectBound 1, 1, 20.997#
5034             ExpectBound 2, 1, 11.0#
        Case 102
5036             ExpectVolume 1580.51#
5037             ExpectBound 1, -1, -1.0#
5038             ExpectBound 1, 1, 1.0#
5039             ExpectSize 0, 59.512#
5040             ExpectSize 1, 2.0#
5041             ExpectSize 2, 57.023#
        Case 103
5043             ExpectBound 1, -1, -0.997#
5044             ExpectBound 1, 1, 20.998#
5045             ExpectSize 0, 28.612#
5046             ExpectSize 1, 21.995#
5047             ExpectSize 2, 28.173#
        Case 104
5049             ExpectBound 0, -1, -11.0#
5050             ExpectBound 1, -1, -0.997#
5051             ExpectBound 2, -1, -11.0#
5052             ExpectBound 0, 1, 11.0#
5053             ExpectBound 2, 1, 11.0#
        Case 105
5055             ExpectVolume 9608.63#
5056             ExpectBound 0, -1, 0.0#
5057             ExpectBound 1, -1, 0.0#
5058             ExpectBound 2, -1, 0.0#
5059             ExpectBound 0, 1, 40.0#
5060             ExpectBound 1, 1, 30.0#
5061             ExpectBound 2, 1, 30.0#
    End Select
5063     FinishChecks
End Sub

Private Function CandidateCount(ByVal index As Long) As Long
5067     Select Case index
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
5094     Select Case index
        Case 9
5096             If number = 1 Then CandidateName = "legacy-routes"
5097             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5098             If number = 3 Then CandidateName = "featurefillet-newer-api"
5099             If number = 4 Then CandidateName = "constant-then-modify"
5100             If number = 5 Then CandidateName = "constant-then-modify-access"
5101             If number = 6 Then CandidateName = "featuredata-no-access"
        Case 10
5103             If number = 1 Then CandidateName = "legacy-routes"
5104             If number = 2 Then CandidateName = "fillet3-no-uniform-flag"
5105             If number = 3 Then CandidateName = "featurefillet-newer-api"
5106             If number = 4 Then CandidateName = "constant-then-modify"
5107             If number = 5 Then CandidateName = "constant-then-modify-access"
5108             If number = 6 Then CandidateName = "featuredata-no-access"
        Case 49
5110             If number = 1 Then CandidateName = "length-less-thickness"
5111             If number = 2 Then CandidateName = "profile-less-thickness"
5112             If number = 3 Then CandidateName = "offset-less-thickness"
5113             If number = 4 Then CandidateName = "unchanged-length"
        Case 50
5115             If number = 1 Then CandidateName = "length-less-thickness"
5116             If number = 2 Then CandidateName = "profile-less-thickness"
5117             If number = 3 Then CandidateName = "offset-less-thickness"
5118             If number = 4 Then CandidateName = "unchanged-length"
        Case 51
5120             If number = 1 Then CandidateName = "length-less-thickness"
5121             If number = 2 Then CandidateName = "profile-less-thickness"
5122             If number = 3 Then CandidateName = "offset-less-thickness"
5123             If number = 4 Then CandidateName = "unchanged-length"
        Case 52
5125             If number = 1 Then CandidateName = "length-less-thickness"
5126             If number = 2 Then CandidateName = "profile-less-thickness"
5127             If number = 3 Then CandidateName = "offset-less-thickness"
5128             If number = 4 Then CandidateName = "unchanged-length"
        Case 53
5130             If number = 1 Then CandidateName = "length-less-thickness"
5131             If number = 2 Then CandidateName = "profile-less-thickness"
5132             If number = 3 Then CandidateName = "offset-less-thickness"
5133             If number = 4 Then CandidateName = "unchanged-length"
        Case 54
5135             If number = 1 Then CandidateName = "length-less-thickness"
5136             If number = 2 Then CandidateName = "profile-less-thickness"
5137             If number = 3 Then CandidateName = "offset-less-thickness"
5138             If number = 4 Then CandidateName = "unchanged-length"
        Case 55
5140             If number = 1 Then CandidateName = "reverse-false"
5141             If number = 2 Then CandidateName = "reverse-true"
5142             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5143             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 56
5145             If number = 1 Then CandidateName = "reverse-false"
5146             If number = 2 Then CandidateName = "reverse-true"
5147             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5148             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 60
5150             If number = 1 Then CandidateName = "reverse-false"
5151             If number = 2 Then CandidateName = "reverse-true"
5152             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5153             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 61
5155             If number = 1 Then CandidateName = "reverse-false"
5156             If number = 2 Then CandidateName = "reverse-true"
5157             If number = 3 Then CandidateName = "edge-other-face-reverse-false"
5158             If number = 4 Then CandidateName = "edge-other-face-reverse-true"
        Case 62
5160             If number = 1 Then CandidateName = "length-less-thickness"
5161             If number = 2 Then CandidateName = "profile-less-thickness"
5162             If number = 3 Then CandidateName = "offset-less-thickness"
5163             If number = 4 Then CandidateName = "unchanged-length"
        Case 86
5165             If number = 1 Then CandidateName = "edge-distance-align1"
5166             If number = 2 Then CandidateName = "edge-distance-align2"
5167             If number = 3 Then CandidateName = "face-distance-align1"
5168             If number = 4 Then CandidateName = "face-distance-align2"
5169             If number = 5 Then CandidateName = "face-distance-flip"
        Case 97
5171             If number = 1 Then CandidateName = "edge-start-vertex"
5172             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5173             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5174             If number = 4 Then CandidateName = "curve-start-vertex"
5175             If number = 5 Then CandidateName = "edge-end-vertex"
5176             If number = 6 Then CandidateName = "origin-on-curve"
        Case 98
5178             If number = 1 Then CandidateName = "edge-start-vertex"
5179             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5180             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5181             If number = 4 Then CandidateName = "curve-start-vertex"
5182             If number = 5 Then CandidateName = "edge-end-vertex"
5183             If number = 6 Then CandidateName = "origin-on-curve"
        Case 99
5185             If number = 1 Then CandidateName = "edge-start-vertex"
5186             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5187             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5188             If number = 4 Then CandidateName = "curve-start-vertex"
5189             If number = 5 Then CandidateName = "edge-end-vertex"
5190             If number = 6 Then CandidateName = "origin-on-curve"
        Case 100
5192             If number = 1 Then CandidateName = "edge-start-vertex"
5193             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5194             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5195             If number = 4 Then CandidateName = "curve-start-vertex"
5196             If number = 5 Then CandidateName = "edge-end-vertex"
5197             If number = 6 Then CandidateName = "origin-on-curve"
        Case 101
5199             If number = 1 Then CandidateName = "edge-start-vertex"
5200             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5201             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5202             If number = 4 Then CandidateName = "curve-start-vertex"
5203             If number = 5 Then CandidateName = "edge-end-vertex"
5204             If number = 6 Then CandidateName = "origin-on-curve"
        Case 102
5206             If number = 1 Then CandidateName = "edge-start-vertex"
5207             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5208             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5209             If number = 4 Then CandidateName = "curve-start-vertex"
5210             If number = 5 Then CandidateName = "edge-end-vertex"
5211             If number = 6 Then CandidateName = "origin-on-curve"
        Case 103
5213             If number = 1 Then CandidateName = "edge-start-vertex"
5214             If number = 2 Then CandidateName = "edge-start-vertex+path-segments"
5215             If number = 3 Then CandidateName = "edge-start-vertex+path-by-name"
5216             If number = 4 Then CandidateName = "curve-start-vertex"
5217             If number = 5 Then CandidateName = "edge-end-vertex"
5218             If number = 6 Then CandidateName = "origin-on-curve"
        Case 104
5220             If number = 1 Then CandidateName = "modify-definition-revolution"
5221             If number = 2 Then CandidateName = "modify-definition-height"
5222             If number = 3 Then CandidateName = "height-pitch-cumulative-height"
5223             If number = 4 Then CandidateName = "revolution-pitch-revolutions"
    End Select
End Function

Private Function IsAssembly(ByVal index As Long) As Boolean
5228     Select Case index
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
5340     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
5344     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
5350     Select Case index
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
5426             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5427             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
5429             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5430             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
5432             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5433             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
5435             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5436             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
5438             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5439             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
5441             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5442             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
5444             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5445             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
5447             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5448             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
5450             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5451             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
5453             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5454             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
5456             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5457             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
5459             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5460             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
5462             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
5463             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
5465             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5466             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
5468             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5469             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
5471             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5472             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
5474             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5475             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
5477             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5478             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
5480             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5481             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
5483             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5484             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
5486             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5487             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
5489             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5490             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
5492             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
5493             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
5504             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
5509     Select Case index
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
5542     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5545     doc.ClearSelection2 True
5546     StartSketch "XY", Nothing, 0.0#
5547     p = LocalPoint(0.0#, 0.0#, 0.0#)
5548     q = p
5549     p(0) = p(0) - 0.01#
5550     p(1) = p(1) - 0.015#
5551     q(0) = q(0) + 0.01#
5552     q(1) = q(1) + 0.015#
5553     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5554     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5556     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5557     EndEntity
5558     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5559     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5560     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5562     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5564     doc.SketchManager.InsertSketch True
5565     Set feature = NewestFeature()
5566     Remember "0", feature
5567     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5570     doc.ClearSelection2 True
5571     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5573     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5575     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5576     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5584     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5587     doc.ClearSelection2 True
5588     StartSketch "XY", Nothing, 0.0#
5589     p = LocalPoint(0.0#, 0.0#, 0.0#)
5590     q = p
5591     p(0) = p(0) - 0.01#
5592     p(1) = p(1) - 0.015#
5593     q(0) = q(0) + 0.01#
5594     q(1) = q(1) + 0.015#
5595     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5596     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5598     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5599     EndEntity
5600     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5601     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5602     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5604     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5606     doc.SketchManager.InsertSketch True
5607     Set feature = NewestFeature()
5608     Remember "0", feature
5609     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5612     doc.ClearSelection2 True
5613     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5615     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5617     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5618     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5627     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5630     doc.ClearSelection2 True
5631     StartSketch "XZ", Nothing, 0.0#
5632     p = LocalPoint(0.02#, 0.0#, 0.0#)
5633     q = LocalPoint(0.03#, 0.0#, 0.04#)
5634     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5635     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5637     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5638     EndEntity
5639     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5640     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5641     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5643     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5645     doc.SketchManager.InsertSketch True
5646     Set feature = NewestFeature()
5647     Remember "0", feature
5648     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5651     doc.ClearSelection2 True
5652     Set feature = Ref("last")
5653     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5655     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5657     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5659     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5661     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5662     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
5671     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
5672     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5674     doc.ClearSelection2 True
5675     StartSketch "XZ", Nothing, 0.0#
5676     p = LocalPoint(0.02#, 0.0#, 0.0#)
5677     q = LocalPoint(0.03#, 0.0#, 0.04#)
5678     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5679     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5681     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5682     EndEntity
5683     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5684     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5685     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5687     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5689     doc.SketchManager.InsertSketch True
5690     Set feature = NewestFeature()
5691     Remember "0", feature
5692     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
5693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5695     doc.ClearSelection2 True
5696     Set feature = Ref("last")
5697     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5701     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5703     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
5705     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
5706     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5715     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5718     doc.ClearSelection2 True
5719     StartSketch "XY", Nothing, 0.0#
5720     p = LocalPoint(0.0#, 0.0#, 0.0#)
5721     q = p
5722     p(0) = p(0) - 0.01#
5723     p(1) = p(1) - 0.015#
5724     q(0) = q(0) + 0.01#
5725     q(1) = q(1) + 0.015#
5726     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5727     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5729     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5730     EndEntity
5731     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5732     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5733     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5735     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5737     doc.SketchManager.InsertSketch True
5738     Set feature = NewestFeature()
5739     Remember "0", feature
5740     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5743     doc.ClearSelection2 True
5744     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5746     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5748     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5749     Remember "1", feature
5750     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5753     doc.ClearSelection2 True
5754     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5755     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5757     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5758     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5767     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5770     doc.ClearSelection2 True
5771     StartSketch "XY", Nothing, 0.0#
5772     p = LocalPoint(0.0#, 0.0#, 0.0#)
5773     q = p
5774     p(0) = p(0) - 0.01#
5775     p(1) = p(1) - 0.015#
5776     q(0) = q(0) + 0.01#
5777     q(1) = q(1) + 0.015#
5778     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5779     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5781     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5782     EndEntity
5783     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5784     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5785     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5787     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5789     doc.SketchManager.InsertSketch True
5790     Set feature = NewestFeature()
5791     Remember "0", feature
5792     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5795     doc.ClearSelection2 True
5796     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5798     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5800     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5801     Remember "1", feature
5802     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5803     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5805     doc.ClearSelection2 True
5806     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
5807     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5809     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
5810     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5818     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5821     doc.ClearSelection2 True
5822     StartSketch "XY", Nothing, 0.0#
5823     p = LocalPoint(0.0#, 0.0#, 0.0#)
5824     q = p
5825     p(0) = p(0) - 0.01#
5826     p(1) = p(1) - 0.015#
5827     q(0) = q(0) + 0.01#
5828     q(1) = q(1) + 0.015#
5829     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5830     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5832     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5833     EndEntity
5834     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5835     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5836     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5838     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5840     doc.SketchManager.InsertSketch True
5841     Set feature = NewestFeature()
5842     Remember "0", feature
5843     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5846     doc.ClearSelection2 True
5847     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5849     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5851     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5852     Remember "1", feature
5853     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5856     doc.ClearSelection2 True
5857     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5859     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5860     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5861     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5869     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5872     doc.ClearSelection2 True
5873     StartSketch "XY", Nothing, 0.0#
5874     p = LocalPoint(0.0#, 0.0#, 0.0#)
5875     q = p
5876     p(0) = p(0) - 0.01#
5877     p(1) = p(1) - 0.015#
5878     q(0) = q(0) + 0.01#
5879     q(1) = q(1) + 0.015#
5880     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5881     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5883     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5884     EndEntity
5885     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5886     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5887     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5889     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5891     doc.SketchManager.InsertSketch True
5892     Set feature = NewestFeature()
5893     Remember "0", feature
5894     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5897     doc.ClearSelection2 True
5898     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5900     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5902     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5903     Remember "1", feature
5904     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
5905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5907     doc.ClearSelection2 True
5908     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5910     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5911     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5912     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5920     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5923     doc.ClearSelection2 True
5924     StartSketch "XY", Nothing, 0.0#
5925     p = LocalPoint(0.0#, 0.0#, 0.0#)
5926     q = p
5927     p(0) = p(0) - 0.01#
5928     p(1) = p(1) - 0.015#
5929     q(0) = q(0) + 0.01#
5930     q(1) = q(1) + 0.015#
5931     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5932     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5934     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5935     EndEntity
5936     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5937     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5938     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5940     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5942     doc.SketchManager.InsertSketch True
5943     Set feature = NewestFeature()
5944     Remember "0", feature
5945     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5948     doc.ClearSelection2 True
5949     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5951     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5953     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5954     Remember "1", feature
5955     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5958     doc.ClearSelection2 True
5959     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5960     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5962     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5963     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5964     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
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
6009     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6012     doc.ClearSelection2 True
6013     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6014     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
6015     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
6016         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6017         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6019         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6020         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6021         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6023         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6025     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6026     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
6036     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6039     doc.ClearSelection2 True
6040     StartSketch "XY", Nothing, 0.0#
6041     p = LocalPoint(0.0#, 0.0#, 0.0#)
6042     q = p
6043     p(0) = p(0) - 0.01#
6044     p(1) = p(1) - 0.015#
6045     q(0) = q(0) + 0.01#
6046     q(1) = q(1) + 0.015#
6047     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6048     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6050     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6051     EndEntity
6052     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6053     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6054     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6056     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6058     doc.SketchManager.InsertSketch True
6059     Set feature = NewestFeature()
6060     Remember "0", feature
6061     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6064     doc.ClearSelection2 True
6065     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6067     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6069     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6070     Remember "1", feature
6071     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
6072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6074     doc.ClearSelection2 True
6075     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
6076     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
6077     If Len(probeCandidate) = 0 Or probeCandidate = "legacy-routes" Then
6078         If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
6079         Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
6081         Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
6082         If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
6083         If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
    Else
6085         Set feature = VariableFilletCandidate(segment, radii, 0)
    End If
6087     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
6088     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6096     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6099     doc.ClearSelection2 True
6100     StartSketch "XY", Nothing, 0.0#
6101     p = LocalPoint(0.0#, 0.0#, 0.0#)
6102     q = p
6103     p(0) = p(0) - 0.01#
6104     p(1) = p(1) - 0.015#
6105     q(0) = q(0) + 0.01#
6106     q(1) = q(1) + 0.015#
6107     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6108     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6110     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6111     EndEntity
6112     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6113     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6114     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6116     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6118     doc.SketchManager.InsertSketch True
6119     Set feature = NewestFeature()
6120     Remember "0", feature
6121     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6124     doc.ClearSelection2 True
6125     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6127     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6129     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6130     Remember "1", feature
6131     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6134     doc.ClearSelection2 True
6135     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6137     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
6138     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6139     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6147     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6150     doc.ClearSelection2 True
6151     StartSketch "XY", Nothing, 0.0#
6152     p = LocalPoint(0.0#, 0.0#, 0.0#)
6153     q = p
6154     p(0) = p(0) - 0.01#
6155     p(1) = p(1) - 0.015#
6156     q(0) = q(0) + 0.01#
6157     q(1) = q(1) + 0.015#
6158     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6159     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6161     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6162     EndEntity
6163     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6164     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6165     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6167     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6169     doc.SketchManager.InsertSketch True
6170     Set feature = NewestFeature()
6171     Remember "0", feature
6172     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6175     doc.ClearSelection2 True
6176     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6178     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6180     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6181     Remember "1", feature
6182     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
6183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6185     doc.ClearSelection2 True
6186     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6188     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
6189     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6190     Remember "2", feature
End Sub

Private Sub Build13()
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
6233     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6236     doc.ClearSelection2 True
6237     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6238     If swMajor >= 34 Then
6239         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6241         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6244         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
6246     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6247     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6255     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6258     doc.ClearSelection2 True
6259     StartSketch "XY", Nothing, 0.0#
6260     p = LocalPoint(0.0#, 0.0#, 0.0#)
6261     q = p
6262     p(0) = p(0) - 0.01#
6263     p(1) = p(1) - 0.015#
6264     q(0) = q(0) + 0.01#
6265     q(1) = q(1) + 0.015#
6266     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6267     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6269     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6270     EndEntity
6271     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6272     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6273     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6275     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6277     doc.SketchManager.InsertSketch True
6278     Set feature = NewestFeature()
6279     Remember "0", feature
6280     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6283     doc.ClearSelection2 True
6284     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6286     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6288     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6289     Remember "1", feature
6290     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
6291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6293     doc.ClearSelection2 True
6294     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
6295     If swMajor >= 34 Then
6296         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6298         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
6301         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
6303     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6304     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6312     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6315     doc.ClearSelection2 True
6316     StartSketch "XY", Nothing, 0.0#
6317     p = LocalPoint(0.0#, 0.0#, 0.0#)
6318     q = p
6319     p(0) = p(0) - 0.01#
6320     p(1) = p(1) - 0.015#
6321     q(0) = q(0) + 0.01#
6322     q(1) = q(1) + 0.015#
6323     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6324     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6326     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6327     EndEntity
6328     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6329     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6330     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6332     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6334     doc.SketchManager.InsertSketch True
6335     Set feature = NewestFeature()
6336     Remember "0", feature
6337     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6340     doc.ClearSelection2 True
6341     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6343     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6345     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6346     Remember "1", feature
6347     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6350     doc.ClearSelection2 True
6351     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
6352     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6353     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6361     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6362     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6364     doc.ClearSelection2 True
6365     StartSketch "XY", Nothing, 0.0#
6366     p = LocalPoint(0.0#, 0.0#, 0.0#)
6367     q = p
6368     p(0) = p(0) - 0.01#
6369     p(1) = p(1) - 0.015#
6370     q(0) = q(0) + 0.01#
6371     q(1) = q(1) + 0.015#
6372     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6373     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6375     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6376     EndEntity
6377     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6378     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6379     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6381     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6383     doc.SketchManager.InsertSketch True
6384     Set feature = NewestFeature()
6385     Remember "0", feature
6386     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6389     doc.ClearSelection2 True
6390     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6392     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6394     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6395     Remember "1", feature
6396     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
6397     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6399     doc.ClearSelection2 True
6400     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
6401     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
6402     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6410     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6413     doc.ClearSelection2 True
6414     StartSketch "XY", Nothing, 0.0#
6415     p = LocalPoint(0.0#, 0.0#, 0.0#)
6416     q = p
6417     p(0) = p(0) - 0.01#
6418     p(1) = p(1) - 0.015#
6419     q(0) = q(0) + 0.01#
6420     q(1) = q(1) + 0.015#
6421     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6422     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6424     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6425     EndEntity
6426     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6427     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6428     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6430     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6432     doc.SketchManager.InsertSketch True
6433     Set feature = NewestFeature()
6434     Remember "0", feature
6435     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6438     doc.ClearSelection2 True
6439     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6441     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6443     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6444     Remember "1", feature
6445     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
6446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6448     doc.ClearSelection2 True
6449     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6451     doc.InsertFeatureShell 0.0015#, False
6452     Set feature = NewestFeature()
6453     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6455     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6456     Remember "2", feature
End Sub

Private Sub Build18()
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
6499     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
6500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6502     doc.ClearSelection2 True
6503     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
6505     doc.InsertFeatureShell 0.002#, False
6506     Set feature = NewestFeature()
6507     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
6509     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
6510     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6521     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6524     doc.ClearSelection2 True
6525     StartSketch "XY", Nothing, 0.0#
6526     p = LocalPoint(0.0#, 0.0#, 0.0#)
6527     q = LocalPoint(0.06#, 0.04#, 0.0#)
6528     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6529     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6531     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6532     EndEntity
6533     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6534     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6535     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6537     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6539     doc.SketchManager.InsertSketch True
6540     Set feature = NewestFeature()
6541     Remember "0", feature
6542     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6545     doc.ClearSelection2 True
6546     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6548     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6550     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6551     Remember "1", feature
6552     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6555     doc.ClearSelection2 True
6556     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6557     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6559     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6560     Remember "hole", feature
6561     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6564     doc.ClearSelection2 True
6565     Set axis1 = WorldAxis(1, 0, 0)
6566     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6568     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6570     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6572     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6573     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6575     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6577     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6578     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6589     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6592     doc.ClearSelection2 True
6593     StartSketch "XY", Nothing, 0.0#
6594     p = LocalPoint(0.0#, 0.0#, 0.0#)
6595     q = LocalPoint(0.06#, 0.04#, 0.0#)
6596     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6597     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6599     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6600     EndEntity
6601     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6602     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6603     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6605     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6607     doc.SketchManager.InsertSketch True
6608     Set feature = NewestFeature()
6609     Remember "0", feature
6610     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6613     doc.ClearSelection2 True
6614     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6616     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6618     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6619     Remember "1", feature
6620     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6623     doc.ClearSelection2 True
6624     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
6625     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6627     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6628     Remember "hole", feature
6629     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
6630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6632     doc.ClearSelection2 True
6633     Set axis1 = WorldAxis(1, 0, 0)
6634     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6636     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6638     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6640     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6641     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6643     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6645     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
6646     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6655     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6658     doc.ClearSelection2 True
6659     StartSketch "XY", Nothing, 0.0#
6660     p = LocalPoint(0.0#, 0.0#, 0.0#)
6661     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6662     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6664     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6665     EndEntity
6666     Require segment, "Sketch entity creation failed"
6667     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6669     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6671     doc.SketchManager.InsertSketch True
6672     Set feature = NewestFeature()
6673     Remember "0", feature
6674     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6677     doc.ClearSelection2 True
6678     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6680     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6682     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6683     Remember "1", feature
6684     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6685     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6687     doc.ClearSelection2 True
6688     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6689     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6691     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6692     Remember "hole", feature
6693     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6696     doc.ClearSelection2 True
6697     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6701     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6702     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6704     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6706     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
6707     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
6716     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6719     doc.ClearSelection2 True
6720     StartSketch "XY", Nothing, 0.0#
6721     p = LocalPoint(0.0#, 0.0#, 0.0#)
6722     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
6723     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6725     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
6726     EndEntity
6727     Require segment, "Sketch entity creation failed"
6728     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6730     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6732     doc.SketchManager.InsertSketch True
6733     Set feature = NewestFeature()
6734     Remember "0", feature
6735     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6738     doc.ClearSelection2 True
6739     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6741     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6743     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6744     Remember "1", feature
6745     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6748     doc.ClearSelection2 True
6749     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
6750     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6752     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6753     Remember "hole", feature
6754     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
6755     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6757     doc.ClearSelection2 True
6758     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
6760     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6762     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
6763     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6765     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
6767     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
6768     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6776     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6777     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6779     doc.ClearSelection2 True
6780     StartSketch "XY", Nothing, 0.0#
6781     p = LocalPoint(0.0#, 0.0#, 0.0#)
6782     q = p
6783     p(0) = p(0) - 0.01#
6784     p(1) = p(1) - 0.015#
6785     q(0) = q(0) + 0.01#
6786     q(1) = q(1) + 0.015#
6787     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6788     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6790     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6791     EndEntity
6792     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6793     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6794     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6796     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6798     doc.SketchManager.InsertSketch True
6799     Set feature = NewestFeature()
6800     Remember "0", feature
6801     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6804     doc.ClearSelection2 True
6805     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6807     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6809     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6810     Remember "1", feature
6811     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6814     doc.ClearSelection2 True
6815     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6816     p = LocalPoint(0.0#, 0.015#, 0.005#)
6817     q = p
6818     p(0) = p(0) - 0.0025#
6819     p(1) = p(1) - 0.0025#
6820     q(0) = q(0) + 0.0025#
6821     q(1) = q(1) + 0.0025#
6822     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6823     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6825     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6826     EndEntity
6827     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6828     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6829     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6831     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6833     doc.SketchManager.InsertSketch True
6834     Set feature = NewestFeature()
6835     Remember "boss_profile", feature
6836     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6837     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6839     doc.ClearSelection2 True
6840     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6842     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6844     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6845     Remember "boss", feature
6846     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6849     doc.ClearSelection2 True
6850     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6852     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6854     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6855     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6857     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6859     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6860     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6868     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6869     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6871     doc.ClearSelection2 True
6872     StartSketch "XY", Nothing, 0.0#
6873     p = LocalPoint(0.0#, 0.0#, 0.0#)
6874     q = p
6875     p(0) = p(0) - 0.01#
6876     p(1) = p(1) - 0.015#
6877     q(0) = q(0) + 0.01#
6878     q(1) = q(1) + 0.015#
6879     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6880     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6882     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6883     EndEntity
6884     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6885     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6886     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6888     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6890     doc.SketchManager.InsertSketch True
6891     Set feature = NewestFeature()
6892     Remember "0", feature
6893     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6896     doc.ClearSelection2 True
6897     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6899     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6901     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6902     Remember "1", feature
6903     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
6904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6906     doc.ClearSelection2 True
6907     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
6908     p = LocalPoint(0.0#, 0.015#, 0.005#)
6909     q = p
6910     p(0) = p(0) - 0.003#
6911     p(1) = p(1) - 0.0025#
6912     q(0) = q(0) + 0.003#
6913     q(1) = q(1) + 0.0025#
6914     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6915     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6917     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6918     EndEntity
6919     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6920     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6921     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6923     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6925     doc.SketchManager.InsertSketch True
6926     Set feature = NewestFeature()
6927     Remember "boss_profile", feature
6928     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
6929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6931     doc.ClearSelection2 True
6932     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6934     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6936     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
6937     Remember "boss", feature
6938     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
6939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6941     doc.ClearSelection2 True
6942     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
6944     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6946     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6947     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6949     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6951     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6952     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6961     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6964     doc.ClearSelection2 True
6965     StartSketch "XY", Nothing, 0.0#
6966     p = LocalPoint(0.0#, 0.0#, 0.0#)
6967     q = LocalPoint(0.03#, 0.0#, 0.0#)
6968     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6969     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6971     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6972     EndEntity
6973     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6975     segment.ConstructionGeometry = False
6976     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6977     p = LocalPoint(0.03#, 0.0#, 0.0#)
6978     q = LocalPoint(0.04#, 0.01#, 0.0#)
6979     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6980     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6981     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6983     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6984     EndEntity
6985     Require segment, "Sketch entity creation failed"
6986     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6987     p = LocalPoint(0.04#, 0.01#, 0.0#)
6988     q = LocalPoint(0.04#, 0.03#, 0.0#)
6989     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6990     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6992     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6993     EndEntity
6994     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6996     segment.ConstructionGeometry = False
6997     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6999     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7001     doc.SketchManager.InsertSketch True
7002     Set feature = NewestFeature()
7003     Remember "path", feature
7004     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7007     doc.ClearSelection2 True
7008     StartSketch "YZ", Nothing, 0.0#
7009     p = LocalPoint(0.0#, 0.0#, 0.0#)
7010     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
7011     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7013     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
7014     EndEntity
7015     Require segment, "Sketch entity creation failed"
7016     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7018     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7020     doc.SketchManager.InsertSketch True
7021     Set feature = NewestFeature()
7022     Remember "profile", feature
7023     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7024     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7026     doc.ClearSelection2 True
7027     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7029     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7030     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7032     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7034     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7035     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
7044     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
7045     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7047     doc.ClearSelection2 True
7048     StartSketch "XY", Nothing, 0.0#
7049     p = LocalPoint(0.0#, 0.0#, 0.0#)
7050     q = LocalPoint(0.03#, 0.0#, 0.0#)
7051     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7052     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7054     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7055     EndEntity
7056     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7058     segment.ConstructionGeometry = False
7059     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7060     p = LocalPoint(0.03#, 0.0#, 0.0#)
7061     q = LocalPoint(0.04#, 0.01#, 0.0#)
7062     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
7063     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
7064     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
7066     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
7067     EndEntity
7068     Require segment, "Sketch entity creation failed"
7069     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
7070     p = LocalPoint(0.04#, 0.01#, 0.0#)
7071     q = LocalPoint(0.04#, 0.03#, 0.0#)
7072     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7073     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7075     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7076     EndEntity
7077     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7079     segment.ConstructionGeometry = False
7080     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7082     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7084     doc.SketchManager.InsertSketch True
7085     Set feature = NewestFeature()
7086     Remember "path", feature
7087     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7090     doc.ClearSelection2 True
7091     StartSketch "YZ", Nothing, 0.0#
7092     p = LocalPoint(0.0#, 0.0#, 0.0#)
7093     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7094     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7096     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7097     EndEntity
7098     Require segment, "Sketch entity creation failed"
7099     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7101     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7103     doc.SketchManager.InsertSketch True
7104     Set feature = NewestFeature()
7105     Remember "profile", feature
7106     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7109     doc.ClearSelection2 True
7110     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7112     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7113     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7115     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7117     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7118     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7127     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7130     doc.ClearSelection2 True
7131     StartSketch "XY", Nothing, 0.0#
7132     p = LocalPoint(0.0#, 0.0#, 0.0#)
7133     q = p
7134     p(0) = p(0) - 0.01#
7135     p(1) = p(1) - 0.01#
7136     q(0) = q(0) + 0.01#
7137     q(1) = q(1) + 0.01#
7138     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7139     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7141     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7142     EndEntity
7143     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7144     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7145     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7147     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7149     doc.SketchManager.InsertSketch True
7150     Set feature = NewestFeature()
7151     Remember "bottom", feature
7152     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
7153     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7155     doc.ClearSelection2 True
7156     StartSketch "XY", Nothing, 0.03#
7157     p = LocalPoint(0.0#, 0.0#, 0.03#)
7158     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7159     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7161     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7162     EndEntity
7163     Require segment, "Sketch entity creation failed"
7164     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7166     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7168     doc.SketchManager.InsertSketch True
7169     Set feature = NewestFeature()
7170     Remember "top", feature
7171     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7172     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7174     doc.ClearSelection2 True
7175     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7177     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7178     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7180     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7182     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7183     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7192     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
7193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7195     doc.ClearSelection2 True
7196     StartSketch "XY", Nothing, 0.0#
7197     p = LocalPoint(0.0#, 0.0#, 0.0#)
7198     q = p
7199     p(0) = p(0) - 0.01#
7200     p(1) = p(1) - 0.01#
7201     q(0) = q(0) + 0.01#
7202     q(1) = q(1) + 0.01#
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
7216     Remember "bottom", feature
7217     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
7218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7220     doc.ClearSelection2 True
7221     StartSketch "XY", Nothing, 0.04#
7222     p = LocalPoint(0.0#, 0.0#, 0.04#)
7223     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7224     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7226     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7227     EndEntity
7228     Require segment, "Sketch entity creation failed"
7229     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7231     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7233     doc.SketchManager.InsertSketch True
7234     Set feature = NewestFeature()
7235     Remember "top", feature
7236     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
7237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7239     doc.ClearSelection2 True
7240     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7242     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
7243     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7245     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
7247     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
7248     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7257     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
7258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7260     doc.ClearSelection2 True
7261     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7263     Set feature = doc.FirstFeature()
7264     Remember "0", feature
7265     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7268     doc.ClearSelection2 True
7269     StartSketch "XY", Nothing, 0.0#
7270     p = LocalPoint(0.0#, 0.0#, 0.0#)
7271     q = p
7272     p(0) = p(0) - 0.01#
7273     p(1) = p(1) - 0.015#
7274     q(0) = q(0) + 0.01#
7275     q(1) = q(1) + 0.015#
7276     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7277     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7279     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7280     EndEntity
7281     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7282     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7283     Set widthDimension = lastDimension
7284     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7286     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7288     doc.SketchManager.InsertSketch True
7289     Set feature = NewestFeature()
7290     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
7291     Set widthDimension = Nothing
7292     Remember "1", feature
7293     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7296     doc.ClearSelection2 True
7297     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7299     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7301     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7302     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7304     Set display = feature.GetFirstDisplayDimension()
7305     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7307     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
7308     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
7317     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
7318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7320     doc.ClearSelection2 True
7321     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
7323     Set feature = doc.FirstFeature()
7324     Remember "0", feature
7325     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
7326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7328     doc.ClearSelection2 True
7329     StartSketch "XY", Nothing, 0.0#
7330     p = LocalPoint(0.0#, 0.0#, 0.0#)
7331     q = p
7332     p(0) = p(0) - 0.0125#
7333     p(1) = p(1) - 0.015#
7334     q(0) = q(0) + 0.0125#
7335     q(1) = q(1) + 0.015#
7336     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7337     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7339     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7340     EndEntity
7341     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7342     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7343     Set widthDimension = lastDimension
7344     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7346     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7348     doc.SketchManager.InsertSketch True
7349     Set feature = NewestFeature()
7350     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
7351     Set widthDimension = Nothing
7352     Remember "1", feature
7353     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7356     doc.ClearSelection2 True
7357     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7359     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7361     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7362     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
7364     Set display = feature.GetFirstDisplayDimension()
7365     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
7367     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
7368     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7375     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
7376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7378     doc.ClearSelection2 True
7379     StartSketch "XY", Nothing, 0.015#
7380     p = LocalPoint(0.0#, 0.0#, 0.015#)
7381     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7382     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7384     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7385     EndEntity
7386     Require segment, "Sketch entity creation failed"
7387     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7389     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7391     doc.SketchManager.InsertSketch True
7392     Set feature = NewestFeature()
7393     Remember "0", feature
7394     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7397     doc.ClearSelection2 True
7398     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7400     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7402     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7403     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7410     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
7411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7413     doc.ClearSelection2 True
7414     StartSketch "XY", Nothing, 0.02#
7415     p = LocalPoint(0.0#, 0.0#, 0.02#)
7416     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
7417     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7419     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
7420     EndEntity
7421     Require segment, "Sketch entity creation failed"
7422     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7424     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7426     doc.SketchManager.InsertSketch True
7427     Set feature = NewestFeature()
7428     Remember "0", feature
7429     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7432     doc.ClearSelection2 True
7433     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7435     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7437     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7438     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7446     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7449     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7451     doc.SketchManager.Insert3DSketch True
7452     p = Array(0.0#, 0.0#, 0.0#)
7453     q = Array(0.02#, 0.0#, 0.0#)
7454     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7455     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7457     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7458     EndEntity
7459     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7461     segment.ConstructionGeometry = False
7462     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7463     p = Array(0.02#, 0.0#, 0.0#)
7464     q = Array(0.02#, 0.02#, 0.01#)
7465     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7466     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7468     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7469     EndEntity
7470     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7472     segment.ConstructionGeometry = False
7473     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7475     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7477     doc.SketchManager.Insert3DSketch True
7478     Set feature = NewestFeature()
7479     Remember "path", feature
7480     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7483     doc.ClearSelection2 True
7484     StartSketch "YZ", Nothing, 0.0#
7485     p = LocalPoint(0.0#, 0.0#, 0.0#)
7486     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7487     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7489     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7490     EndEntity
7491     Require segment, "Sketch entity creation failed"
7492     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7496     doc.SketchManager.InsertSketch True
7497     Set feature = NewestFeature()
7498     Remember "profile", feature
7499     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7502     doc.ClearSelection2 True
7503     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7505     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7506     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7508     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7510     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7511     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
7519     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
7520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7522     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7524     doc.SketchManager.Insert3DSketch True
7525     p = Array(0.0#, 0.0#, 0.0#)
7526     q = Array(0.02#, 0.0#, 0.0#)
7527     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7528     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7530     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7531     EndEntity
7532     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7534     segment.ConstructionGeometry = False
7535     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7536     p = Array(0.02#, 0.0#, 0.0#)
7537     q = Array(0.02#, 0.02#, 0.015#)
7538     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7539     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7541     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7542     EndEntity
7543     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7545     segment.ConstructionGeometry = False
7546     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7548     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
7550     doc.SketchManager.Insert3DSketch True
7551     Set feature = NewestFeature()
7552     Remember "path", feature
7553     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
7554     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7556     doc.ClearSelection2 True
7557     StartSketch "YZ", Nothing, 0.0#
7558     p = LocalPoint(0.0#, 0.0#, 0.0#)
7559     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
7560     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7562     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
7563     EndEntity
7564     Require segment, "Sketch entity creation failed"
7565     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7567     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7569     doc.SketchManager.InsertSketch True
7570     Set feature = NewestFeature()
7571     Remember "profile", feature
7572     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
7573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7575     doc.ClearSelection2 True
7576     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7578     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
7579     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7581     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
7583     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
7584     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7593     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7596     doc.ClearSelection2 True
7597     StartSketch "XY", Nothing, 0.0#
7598     p = LocalPoint(0.0#, 0.0#, 0.0#)
7599     q = p
7600     p(0) = p(0) - 0.01#
7601     p(1) = p(1) - 0.015#
7602     q(0) = q(0) + 0.01#
7603     q(1) = q(1) + 0.015#
7604     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7605     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7607     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7608     EndEntity
7609     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7610     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7611     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7613     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7615     doc.SketchManager.InsertSketch True
7616     Set feature = NewestFeature()
7617     Remember "0", feature
7618     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7621     doc.ClearSelection2 True
7622     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7624     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7626     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7627     Remember "1", feature
7628     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
7629     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7631     doc.ClearSelection2 True
7632     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7634     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7636     doc.GraphicsRedraw2
7637     Set feature = lastFeature
7638     Remember "2", feature
End Sub

Private Sub Build36()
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
7693     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
7694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7696     doc.ClearSelection2 True
7697     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7699     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7701     doc.GraphicsRedraw2
7702     Set feature = lastFeature
7703     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
7710     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7713     doc.ClearSelection2 True
7714     StartSketch "XY", Nothing, 0.0#
7715     p = LocalPoint(0.0#, 0.0#, 0.0#)
7716     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
7717     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
7719     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
7720     EndEntity
7721     Require segment, "Sketch entity creation failed"
7722     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7724     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7726     doc.SketchManager.InsertSketch True
7727     Set feature = NewestFeature()
7728     Remember "0", feature
7729     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7732     doc.ClearSelection2 True
7733     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7735     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7737     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7738     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7746     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7747     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7749     doc.ClearSelection2 True
7750     StartSketch "XY", Nothing, 0.0#
7751     p = LocalPoint(0.0#, 0.0#, 0.0#)
7752     q = LocalPoint(0.1#, 0.06#, 0.0#)
7753     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7754     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7756     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7757     EndEntity
7758     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7759     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7760     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7762     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7764     doc.SketchManager.InsertSketch True
7765     Set feature = NewestFeature()
7766     Remember "0", feature
7767     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7770     doc.ClearSelection2 True
7771     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7772     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7780     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7781     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7783     doc.ClearSelection2 True
7784     StartSketch "XY", Nothing, 0.0#
7785     p = LocalPoint(0.0#, 0.0#, 0.0#)
7786     q = LocalPoint(0.1#, 0.06#, 0.0#)
7787     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7788     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7790     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7791     EndEntity
7792     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7793     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7794     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7796     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7798     doc.SketchManager.InsertSketch True
7799     Set feature = NewestFeature()
7800     Remember "0", feature
7801     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7804     doc.ClearSelection2 True
7805     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
7806     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7815     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7816     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7818     doc.ClearSelection2 True
7819     StartSketch "XY", Nothing, 0.0#
7820     p = LocalPoint(0.0#, 0.0#, 0.0#)
7821     q = LocalPoint(0.1#, 0.06#, 0.0#)
7822     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7823     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7825     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7826     EndEntity
7827     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7828     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7829     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7831     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7833     doc.SketchManager.InsertSketch True
7834     Set feature = NewestFeature()
7835     Remember "0", feature
7836     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7837     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7839     doc.ClearSelection2 True
7840     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7841     Remember "1", feature
7842     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7845     doc.ClearSelection2 True
7846     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7847     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7848     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7857     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7860     doc.ClearSelection2 True
7861     StartSketch "XY", Nothing, 0.0#
7862     p = LocalPoint(0.0#, 0.0#, 0.0#)
7863     q = LocalPoint(0.1#, 0.06#, 0.0#)
7864     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7865     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7867     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7868     EndEntity
7869     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7870     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7871     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7873     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7875     doc.SketchManager.InsertSketch True
7876     Set feature = NewestFeature()
7877     Remember "0", feature
7878     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7881     doc.ClearSelection2 True
7882     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7883     Remember "1", feature
7884     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7887     doc.ClearSelection2 True
7888     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7889     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7890     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7899     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7902     doc.ClearSelection2 True
7903     StartSketch "XY", Nothing, 0.0#
7904     p = LocalPoint(0.0#, 0.0#, 0.0#)
7905     q = LocalPoint(0.1#, 0.06#, 0.0#)
7906     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7907     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7909     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7910     EndEntity
7911     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7912     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7913     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7915     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7917     doc.SketchManager.InsertSketch True
7918     Set feature = NewestFeature()
7919     Remember "0", feature
7920     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7923     doc.ClearSelection2 True
7924     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7925     Remember "1", feature
7926     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7929     doc.ClearSelection2 True
7930     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7931     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7932     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7941     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7944     doc.ClearSelection2 True
7945     StartSketch "XY", Nothing, 0.0#
7946     p = LocalPoint(0.0#, 0.0#, 0.0#)
7947     q = LocalPoint(0.1#, 0.06#, 0.0#)
7948     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7949     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7951     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7952     EndEntity
7953     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7954     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7955     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7957     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7959     doc.SketchManager.InsertSketch True
7960     Set feature = NewestFeature()
7961     Remember "0", feature
7962     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7965     doc.ClearSelection2 True
7966     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7967     Remember "1", feature
7968     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7971     doc.ClearSelection2 True
7972     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7973     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7974     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7983     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7984     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7986     doc.ClearSelection2 True
7987     StartSketch "XY", Nothing, 0.0#
7988     p = LocalPoint(0.0#, 0.0#, 0.0#)
7989     q = LocalPoint(0.1#, 0.06#, 0.0#)
7990     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7991     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7993     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7994     EndEntity
7995     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7996     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7997     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7999     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8001     doc.SketchManager.InsertSketch True
8002     Set feature = NewestFeature()
8003     Remember "0", feature
8004     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8007     doc.ClearSelection2 True
8008     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8009     Remember "1", feature
8010     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8013     doc.ClearSelection2 True
8014     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8015     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
8016     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8026     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8029     doc.ClearSelection2 True
8030     StartSketch "XY", Nothing, 0.0#
8031     p = LocalPoint(0.0#, 0.0#, 0.0#)
8032     q = LocalPoint(0.1#, 0.06#, 0.0#)
8033     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8034     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8036     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8037     EndEntity
8038     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8039     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8040     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8042     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8044     doc.SketchManager.InsertSketch True
8045     Set feature = NewestFeature()
8046     Remember "0", feature
8047     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8048     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8050     doc.ClearSelection2 True
8051     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8052     Remember "1", feature
8053     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
8057     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8058     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
8059     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8060     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
8070     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8071     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8073     doc.ClearSelection2 True
8074     StartSketch "XY", Nothing, 0.0#
8075     p = LocalPoint(0.0#, 0.0#, 0.0#)
8076     q = LocalPoint(0.1#, 0.06#, 0.0#)
8077     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8078     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8080     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8081     EndEntity
8082     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8083     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8084     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8086     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8088     doc.SketchManager.InsertSketch True
8089     Set feature = NewestFeature()
8090     Remember "0", feature
8091     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8092     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8094     doc.ClearSelection2 True
8095     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8096     Remember "1", feature
8097     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8100     doc.ClearSelection2 True
8101     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8102     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
8103     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8104     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8113     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8116     doc.ClearSelection2 True
8117     StartSketch "XY", Nothing, 0.0#
8118     p = LocalPoint(0.0#, 0.0#, 0.0#)
8119     q = LocalPoint(0.1#, 0.06#, 0.0#)
8120     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8121     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8123     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8124     EndEntity
8125     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8126     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8127     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8129     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8131     doc.SketchManager.InsertSketch True
8132     Set feature = NewestFeature()
8133     Remember "0", feature
8134     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8137     doc.ClearSelection2 True
8138     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8139     Remember "1", feature
8140     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8143     doc.ClearSelection2 True
8144     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8145     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
8146     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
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
8186     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8189     doc.ClearSelection2 True
8190     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8191     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8192     Set flangeEdges(0) = segment
8193     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8194     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8195     Set flangeEdges(1) = segment
8196     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8197     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8198     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8199     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8208     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8211     doc.ClearSelection2 True
8212     StartSketch "XY", Nothing, 0.0#
8213     p = LocalPoint(0.0#, 0.0#, 0.0#)
8214     q = LocalPoint(0.1#, 0.06#, 0.0#)
8215     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8216     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8218     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8219     EndEntity
8220     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8221     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8222     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8224     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8226     doc.SketchManager.InsertSketch True
8227     Set feature = NewestFeature()
8228     Remember "0", feature
8229     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8230     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8232     doc.ClearSelection2 True
8233     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8234     Remember "1", feature
8235     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8238     doc.ClearSelection2 True
8239     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8240     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8241     Set flangeEdges(0) = segment
8242     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8243     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8244     Set flangeEdges(1) = segment
8245     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8246     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8247     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
8248     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8257     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8260     doc.ClearSelection2 True
8261     StartSketch "XY", Nothing, 0.0#
8262     p = LocalPoint(0.0#, 0.0#, 0.0#)
8263     q = LocalPoint(0.1#, 0.06#, 0.0#)
8264     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8265     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8267     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8268     EndEntity
8269     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8270     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8271     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8273     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8275     doc.SketchManager.InsertSketch True
8276     Set feature = NewestFeature()
8277     Remember "0", feature
8278     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8281     doc.ClearSelection2 True
8282     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8283     Remember "1", feature
8284     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8287     doc.ClearSelection2 True
8288     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8289     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8290     Set flangeEdges(0) = segment
8291     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8292     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8293     Set flangeEdges(1) = segment
8294     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8295     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8296     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
8297     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8306     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8309     doc.ClearSelection2 True
8310     StartSketch "XY", Nothing, 0.0#
8311     p = LocalPoint(0.0#, 0.0#, 0.0#)
8312     q = LocalPoint(0.1#, 0.06#, 0.0#)
8313     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8314     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8316     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8317     EndEntity
8318     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8319     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8320     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8322     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8324     doc.SketchManager.InsertSketch True
8325     Set feature = NewestFeature()
8326     Remember "0", feature
8327     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8330     doc.ClearSelection2 True
8331     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8332     Remember "1", feature
8333     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8334     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8336     doc.ClearSelection2 True
8337     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8338     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8339     Set flangeEdges(0) = segment
8340     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8341     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8342     Set flangeEdges(1) = segment
8343     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8344     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8345     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
8346     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8355     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8356     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8358     doc.ClearSelection2 True
8359     StartSketch "XY", Nothing, 0.0#
8360     p = LocalPoint(0.0#, 0.0#, 0.0#)
8361     q = LocalPoint(0.1#, 0.06#, 0.0#)
8362     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8363     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8365     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8366     EndEntity
8367     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8368     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8369     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8371     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8373     doc.SketchManager.InsertSketch True
8374     Set feature = NewestFeature()
8375     Remember "0", feature
8376     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8379     doc.ClearSelection2 True
8380     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8381     Remember "1", feature
8382     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8385     doc.ClearSelection2 True
8386     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8387     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8388     Set flangeEdges(0) = segment
8389     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8390     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8391     Set flangeEdges(1) = segment
8392     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8393     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
8394     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
8395     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8404     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8407     doc.ClearSelection2 True
8408     StartSketch "XY", Nothing, 0.0#
8409     p = LocalPoint(0.0#, 0.0#, 0.0#)
8410     q = LocalPoint(0.1#, 0.06#, 0.0#)
8411     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8412     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8414     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8415     EndEntity
8416     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8417     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8418     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8420     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8422     doc.SketchManager.InsertSketch True
8423     Set feature = NewestFeature()
8424     Remember "0", feature
8425     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8426     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8428     doc.ClearSelection2 True
8429     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8430     Remember "1", feature
8431     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8432     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8434     doc.ClearSelection2 True
8435     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8436     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8437     Set flangeEdges(0) = segment
8438     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8439     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8440     Set flangeEdges(1) = segment
8441     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8442     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
8443     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8444     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8453     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8454     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8456     doc.ClearSelection2 True
8457     StartSketch "XY", Nothing, 0.0#
8458     p = LocalPoint(0.0#, 0.0#, 0.0#)
8459     q = LocalPoint(0.1#, 0.06#, 0.0#)
8460     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8461     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8463     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8464     EndEntity
8465     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8466     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8467     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8469     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8471     doc.SketchManager.InsertSketch True
8472     Set feature = NewestFeature()
8473     Remember "0", feature
8474     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8477     doc.ClearSelection2 True
8478     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8479     Remember "1", feature
8480     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8483     doc.ClearSelection2 True
8484     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8485     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8486     Remember "2", feature
8487     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8490     doc.ClearSelection2 True
8491     p = Array(0.05#, 0.06#, 0.022#)
8492     p(2) = FlangeTop(p(2), 2, 1)
8493     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1, 0.002#)
8494     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8503     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8504     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8506     doc.ClearSelection2 True
8507     StartSketch "XY", Nothing, 0.0#
8508     p = LocalPoint(0.0#, 0.0#, 0.0#)
8509     q = LocalPoint(0.1#, 0.06#, 0.0#)
8510     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8511     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8513     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8514     EndEntity
8515     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8516     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8517     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8519     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8521     doc.SketchManager.InsertSketch True
8522     Set feature = NewestFeature()
8523     Remember "0", feature
8524     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8527     doc.ClearSelection2 True
8528     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8529     Remember "1", feature
8530     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8531     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8533     doc.ClearSelection2 True
8534     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8535     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8536     Remember "2", feature
8537     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8540     doc.ClearSelection2 True
8541     p = Array(0.05#, 0.06#, 0.022#)
8542     p(2) = FlangeTop(p(2), 2, 1)
8543     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1, 0.002#)
8544     Remember "3", feature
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
8565     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8568     doc.ClearSelection2 True
8569     StartSketch "XY", Nothing, 0.0#
8570     p = LocalPoint(0.0#, 0.0#, 0.0#)
8571     q = LocalPoint(0.1#, 0.06#, 0.0#)
8572     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8573     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8575     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8576     EndEntity
8577     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8578     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8579     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8581     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8583     doc.SketchManager.InsertSketch True
8584     Set feature = NewestFeature()
8585     Remember "0", feature
8586     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8589     doc.ClearSelection2 True
8590     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8591     Remember "1", feature
8592     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8595     doc.ClearSelection2 True
8596     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8597     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8598     Remember "2", feature
8599     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8602     doc.ClearSelection2 True
8603     p = Array(0.05#, 0.06#, 0.022#)
8604     p(2) = FlangeTop(p(2), 2, 1)
8605     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1, 0.002#)
8606     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
8642     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8643     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8645     doc.ClearSelection2 True
8646     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8647     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
8648     Remember "2", feature
8649     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8650     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8652     doc.ClearSelection2 True
8653     p = Array(0.05#, 0.06#, 0.022#)
8654     p(2) = FlangeTop(p(2), 2, 1)
8655     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1, 0.002#)
8656     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8665     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8668     doc.ClearSelection2 True
8669     StartSketch "XY", Nothing, 0.0#
8670     p = LocalPoint(0.0#, 0.0#, 0.0#)
8671     q = LocalPoint(0.1#, 0.06#, 0.0#)
8672     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8673     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8675     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8676     EndEntity
8677     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8678     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8679     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8681     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8683     doc.SketchManager.InsertSketch True
8684     Set feature = NewestFeature()
8685     Remember "0", feature
8686     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8689     doc.ClearSelection2 True
8690     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8691     Remember "1", feature
8692     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8693     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8695     doc.ClearSelection2 True
8696     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
8697     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8698     Set flangeEdges(0) = segment
8699     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8700     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
8701     Set flangeEdges(1) = segment
8702     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, False), 2, 1, Empty, Empty)
8703     Set feature = FlangeFeature(2, 1.5707963267948966#, MultiEdgeLength(0.02#, 0.002#, True), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
8704     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
8705     Remember "2", feature
8706     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8709     doc.ClearSelection2 True
8710     Set feature = FoldedFlatPattern()
8711     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8720     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8721     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8723     doc.ClearSelection2 True
8724     StartSketch "XY", Nothing, 0.0#
8725     p = LocalPoint(0.0#, 0.0#, 0.0#)
8726     q = LocalPoint(0.1#, 0.06#, 0.0#)
8727     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8728     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8730     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8731     EndEntity
8732     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8733     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8734     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8736     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8738     doc.SketchManager.InsertSketch True
8739     Set feature = NewestFeature()
8740     Remember "0", feature
8741     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8744     doc.ClearSelection2 True
8745     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8746     Remember "1", feature
8747     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8750     doc.ClearSelection2 True
8751     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8752     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
8753     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8762     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8765     doc.ClearSelection2 True
8766     StartSketch "XY", Nothing, 0.0#
8767     p = LocalPoint(0.0#, 0.0#, 0.0#)
8768     q = LocalPoint(0.1#, 0.06#, 0.0#)
8769     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8770     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8772     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8773     EndEntity
8774     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8775     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8776     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8778     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8780     doc.SketchManager.InsertSketch True
8781     Set feature = NewestFeature()
8782     Remember "0", feature
8783     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8786     doc.ClearSelection2 True
8787     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8788     Remember "1", feature
8789     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8792     doc.ClearSelection2 True
8793     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8794     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8795     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8804     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8807     doc.ClearSelection2 True
8808     StartSketch "XY", Nothing, 0.0#
8809     p = LocalPoint(0.0#, 0.0#, 0.0#)
8810     q = LocalPoint(0.1#, 0.06#, 0.0#)
8811     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8812     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8814     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8815     EndEntity
8816     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8817     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8818     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8820     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8822     doc.SketchManager.InsertSketch True
8823     Set feature = NewestFeature()
8824     Remember "0", feature
8825     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8826     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8828     doc.ClearSelection2 True
8829     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8830     Remember "1", feature
8831     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8834     doc.ClearSelection2 True
8835     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8836     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
8837     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8846     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8849     doc.ClearSelection2 True
8850     StartSketch "XY", Nothing, 0.0#
8851     p = LocalPoint(0.0#, 0.0#, 0.0#)
8852     q = LocalPoint(0.1#, 0.06#, 0.0#)
8853     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8854     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8856     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8857     EndEntity
8858     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8859     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8860     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8862     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8864     doc.SketchManager.InsertSketch True
8865     Set feature = NewestFeature()
8866     Remember "0", feature
8867     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8870     doc.ClearSelection2 True
8871     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8872     Remember "1", feature
8873     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8876     doc.ClearSelection2 True
8877     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
8878     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
8879     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8887     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8890     doc.ClearSelection2 True
8891     StartSketch "XY", Nothing, 0.0#
8892     p = LocalPoint(0.0#, 0.0#, 0.0#)
8893     q = LocalPoint(0.1#, 0.06#, 0.0#)
8894     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8895     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8897     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8898     EndEntity
8899     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8900     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8901     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8903     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8905     doc.SketchManager.InsertSketch True
8906     Set feature = NewestFeature()
8907     Remember "0", feature
8908     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8909     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8911     doc.ClearSelection2 True
8912     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8913     Remember "1", feature
8914     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8917     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8919     doc.ClearSelection2 True
8920     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8921     Set feature = BreakCornerFeature(0.003#)
8922     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8930     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8933     doc.ClearSelection2 True
8934     StartSketch "XY", Nothing, 0.0#
8935     p = LocalPoint(0.0#, 0.0#, 0.0#)
8936     q = LocalPoint(0.1#, 0.06#, 0.0#)
8937     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8938     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8940     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8941     EndEntity
8942     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8943     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8944     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8946     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8948     doc.SketchManager.InsertSketch True
8949     Set feature = NewestFeature()
8950     Remember "0", feature
8951     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8954     doc.ClearSelection2 True
8955     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8956     Remember "1", feature
8957     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8960     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8962     doc.ClearSelection2 True
8963     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8964     Set feature = BreakCornerFeature(0.005#)
8965     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
9000     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9003     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
9005     doc.ClearSelection2 True
9006     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
9007     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
9008     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
9009     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
9010     Set feature = BreakCornerFeature(0.003#)
9011     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9020     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9023     doc.ClearSelection2 True
9024     StartSketch "XY", Nothing, 0.0#
9025     p = LocalPoint(0.0#, 0.0#, 0.0#)
9026     q = LocalPoint(0.1#, 0.06#, 0.0#)
9027     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9028     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9030     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9031     EndEntity
9032     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9033     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9034     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9036     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9038     doc.SketchManager.InsertSketch True
9039     Set feature = NewestFeature()
9040     Remember "0", feature
9041     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9042     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9044     doc.ClearSelection2 True
9045     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9046     Remember "1", feature
9047     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9048     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9050     doc.ClearSelection2 True
9051     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9052     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9054     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9055     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9066     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9069     doc.ClearSelection2 True
9070     StartSketch "XY", Nothing, 0.0#
9071     p = LocalPoint(0.0#, 0.0#, 0.0#)
9072     q = LocalPoint(0.1#, 0.06#, 0.0#)
9073     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9074     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9076     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9077     EndEntity
9078     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9079     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9080     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9082     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9084     doc.SketchManager.InsertSketch True
9085     Set feature = NewestFeature()
9086     Remember "0", feature
9087     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9090     doc.ClearSelection2 True
9091     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9092     Remember "1", feature
9093     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9094     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9096     doc.ClearSelection2 True
9097     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9098     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9100     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9101     Remember "hole", feature
9102     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9105     doc.ClearSelection2 True
9106     Set axis1 = WorldAxis(1, 0, 0)
9107     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9109     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9111     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9113     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9114     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9116     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9118     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9119     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9130     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9133     doc.ClearSelection2 True
9134     StartSketch "XY", Nothing, 0.0#
9135     p = LocalPoint(0.0#, 0.0#, 0.0#)
9136     q = LocalPoint(0.1#, 0.06#, 0.0#)
9137     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9138     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9140     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9141     EndEntity
9142     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9143     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9144     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9146     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9148     doc.SketchManager.InsertSketch True
9149     Set feature = NewestFeature()
9150     Remember "0", feature
9151     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9154     doc.ClearSelection2 True
9155     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9156     Remember "1", feature
9157     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9160     doc.ClearSelection2 True
9161     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9162     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9164     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9165     Remember "hole", feature
9166     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9167     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9169     doc.ClearSelection2 True
9170     Set axis1 = WorldAxis(1, 0, 0)
9171     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9173     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9175     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9177     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9178     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9180     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9182     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9183     Remember "pattern", feature
9184     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9187     doc.ClearSelection2 True
9188     Set feature = ReferencePlane("YZ", 0.05#)
9189     Remember "4", feature
9190     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9193     doc.ClearSelection2 True
9194     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9196     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9198     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9199     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9201     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9202     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9204     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9206     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9207     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
9218     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
9219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9221     doc.ClearSelection2 True
9222     StartSketch "XY", Nothing, 0.0#
9223     p = LocalPoint(0.0#, 0.0#, 0.0#)
9224     q = LocalPoint(0.1#, 0.06#, 0.0#)
9225     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9226     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
9228     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
9229     EndEntity
9230     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
9231     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
9232     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
9234     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9236     doc.SketchManager.InsertSketch True
9237     Set feature = NewestFeature()
9238     Remember "0", feature
9239     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9242     doc.ClearSelection2 True
9243     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
9244     Remember "1", feature
9245     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9246     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9248     doc.ClearSelection2 True
9249     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
9250     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9252     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9253     Remember "hole", feature
9254     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
9255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9257     doc.ClearSelection2 True
9258     Set axis1 = WorldAxis(1, 0, 0)
9259     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9261     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9263     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9265     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
9266     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9268     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9270     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
9271     Remember "pattern", feature
9272     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
9273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9275     doc.ClearSelection2 True
9276     Set feature = ReferencePlane("YZ", 0.05#)
9277     Remember "4", feature
9278     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
9279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9281     doc.ClearSelection2 True
9282     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
9284     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9286     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
9287     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9289     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
9290     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9292     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
9294     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
9295     Remember "5", feature
9296     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
9297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9299     doc.ClearSelection2 True
9300     Set feature = FoldedFlatPattern()
9301     Remember "6", feature
End Sub

Private Sub Build74()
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
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
9326     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9329     doc.ClearSelection2 True
9330     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9331     Set feature = InsertComponent("P01a", "block", transform, True)
9332     Remember "0", feature
9333     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9334     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9336     doc.ClearSelection2 True
9337     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9338     Set feature = InsertComponent("P02a", "ring", transform, False)
9339     Remember "1", feature
9340     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
9341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9343     doc.ClearSelection2 True
9344     Set feature = components("block")
9345     Ground feature, False
9346     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
9352     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9355     doc.ClearSelection2 True
9356     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9357     Set feature = InsertComponent("P01a", "block", transform, True)
9358     Remember "0", feature
9359     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9362     doc.ClearSelection2 True
9363     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9364     Set feature = InsertComponent("P02a", "ring", transform, False)
9365     Remember "1", feature
9366     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
9367     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9369     doc.ClearSelection2 True
9370     Set feature = components("ring")
9371     Ground feature, True
9372     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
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
9392     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
9393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9395     doc.ClearSelection2 True
9396     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
9398     feature.Visible = 0
9399     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
9405     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9408     doc.ClearSelection2 True
9409     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9410     Set feature = InsertComponent("P01a", "block", transform, True)
9411     Remember "0", feature
9412     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9415     doc.ClearSelection2 True
9416     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9417     Set feature = InsertComponent("P02a", "ring", transform, False)
9418     Remember "1", feature
9419     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
9420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9422     doc.ClearSelection2 True
9423     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
9425     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
9426     Remember "2", feature
End Sub

Private Sub Build79()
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
9446     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9449     doc.ClearSelection2 True
9450     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9452     doc.ClearSelection2 True
9453     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9454     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9455     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9456     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
9462     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9465     doc.ClearSelection2 True
9466     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9467     Set feature = InsertComponent("P01a", "block", transform, True)
9468     Remember "0", feature
9469     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9472     doc.ClearSelection2 True
9473     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9474     Set feature = InsertComponent("P02a", "ring", transform, False)
9475     Remember "1", feature
9476     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9479     doc.ClearSelection2 True
9480     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9482     doc.ClearSelection2 True
9483     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9484     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9485     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9486     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
9492     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9493     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9495     doc.ClearSelection2 True
9496     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9497     Set feature = InsertComponent("P01a", "block", transform, True)
9498     Remember "0", feature
9499     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9502     doc.ClearSelection2 True
9503     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9504     Set feature = InsertComponent("P02a", "ring", transform, False)
9505     Remember "1", feature
9506     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9509     doc.ClearSelection2 True
9510     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9512     doc.ClearSelection2 True
9513     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9514     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9515     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9516     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
9522     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9525     doc.ClearSelection2 True
9526     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9527     Set feature = InsertComponent("P01a", "block", transform, True)
9528     Remember "0", feature
9529     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9530     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9532     doc.ClearSelection2 True
9533     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9534     Set feature = InsertComponent("P02a", "ring", transform, False)
9535     Remember "1", feature
9536     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9537     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9539     doc.ClearSelection2 True
9540     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9542     doc.ClearSelection2 True
9543     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
9544     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
9545     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9546     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
9552     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9555     doc.ClearSelection2 True
9556     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9557     Set feature = InsertComponent("P01a", "block", transform, True)
9558     Remember "0", feature
9559     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9562     doc.ClearSelection2 True
9563     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9564     Set feature = InsertComponent("P02a", "ring", transform, False)
9565     Remember "1", feature
9566     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9569     doc.ClearSelection2 True
9570     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9572     doc.ClearSelection2 True
9573     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9574     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9575     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
9576     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
9582     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9585     doc.ClearSelection2 True
9586     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9587     Set feature = InsertComponent("P01a", "block", transform, True)
9588     Remember "0", feature
9589     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9592     doc.ClearSelection2 True
9593     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9594     Set feature = InsertComponent("P02a", "ring", transform, False)
9595     Remember "1", feature
9596     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9599     doc.ClearSelection2 True
9600     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9602     doc.ClearSelection2 True
9603     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
9604     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
9605     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
9606     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
9612     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9615     doc.ClearSelection2 True
9616     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9617     Set feature = InsertComponent("P03a", "P03a", transform, True)
9618     Remember "0", feature
9619     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9622     doc.ClearSelection2 True
9623     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9624     Set feature = InsertComponent("P16a", "P16a", transform, False)
9625     Remember "1", feature
9626     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9629     doc.ClearSelection2 True
9630     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9632     doc.ClearSelection2 True
9633     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9634     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9635     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9636     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9638     doc.ClearSelection2 True
9639     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9640     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9641     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9642     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
9648     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9651     doc.ClearSelection2 True
9652     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9653     Set feature = InsertComponent("P03a", "P03a", transform, True)
9654     Remember "0", feature
9655     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9656     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9658     doc.ClearSelection2 True
9659     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9660     Set feature = InsertComponent("P16a", "P16a", transform, False)
9661     Remember "1", feature
9662     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9665     doc.ClearSelection2 True
9666     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9668     doc.ClearSelection2 True
9669     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9670     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9671     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9672     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
9674     doc.ClearSelection2 True
9675     Pick ProbeMateEntity("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
9676     Pick ProbeMateEntity("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
9677     Set feature = CreateMate(5, ProbeMateAlign(), ProbeMateFlip(), 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
9678     Remember "2", feature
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
9690     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9693     doc.ClearSelection2 True
9694     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9695     Set feature = InsertComponent("P01a", "P01a", transform, True)
9696     Remember "0", feature
9697     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9698     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9700     doc.ClearSelection2 True
9701     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9702     Set feature = InsertComponent("P16a", "P16a", transform, False)
9703     Remember "1", feature
9704     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9707     doc.ClearSelection2 True
9708     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9709     tangentTry = 0
9710     tangentAlign = 1
9711     tangentLog = ""
9712     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9714         doc.ClearSelection2 True
9715         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9716         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9717         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9718         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
9719         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9720         If tangentOk Then Exit Do
9721         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
9722         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9724         doc.EditUndo2 1
9725         tangentAlign = 1 - tangentAlign
9726         tangentTry = tangentTry + 1
    Loop
9728     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9729     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9730     Remember "2", feature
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
9742     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9745     doc.ClearSelection2 True
9746     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9747     Set feature = InsertComponent("P01a", "P01a", transform, True)
9748     Remember "0", feature
9749     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9752     doc.ClearSelection2 True
9753     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9754     Set feature = InsertComponent("P16a", "P16a", transform, False)
9755     Remember "1", feature
9756     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9759     doc.ClearSelection2 True
9760     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
9761     tangentTry = 0
9762     tangentAlign = 0
9763     tangentLog = ""
9764     Do
    stepLabel = currentIdentity & ": ClearSelection2"
9766         doc.ClearSelection2 True
9767         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
9768         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
9769         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
9770         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
9771         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
9772         If tangentOk Then Exit Do
9773         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
9774         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
9776         doc.EditUndo2 1
9777         tangentAlign = 1 - tangentAlign
9778         tangentTry = tangentTry + 1
    Loop
9780     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
9781     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
9782     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9791     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9794     doc.ClearSelection2 True
9795     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9796     Set feature = InsertComponent("P01a", "block", transform, True)
9797     Remember "0", feature
9798     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9801     doc.ClearSelection2 True
9802     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9803     Set feature = InsertComponent("P02a", "ring", transform, False)
9804     Remember "1", feature
9805     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9808     doc.ClearSelection2 True
9809     Set axis1 = WorldAxis(1, 0, 0)
9810     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9812     doc.ClearSelection2 True
9813     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9815     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9817     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9819     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9821     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9823     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9825     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9826     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
9835     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9838     doc.ClearSelection2 True
9839     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9840     Set feature = InsertComponent("P01a", "block", transform, True)
9841     Remember "0", feature
9842     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9845     doc.ClearSelection2 True
9846     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9847     Set feature = InsertComponent("P02a", "ring", transform, False)
9848     Remember "1", feature
9849     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
9850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9852     doc.ClearSelection2 True
9853     Set axis1 = WorldAxis(1, 0, 0)
9854     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
9856     doc.ClearSelection2 True
9857     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
9859     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
9861     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
9863     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9865     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9867     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
9869     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
9870     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
9876     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9877     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9879     doc.ClearSelection2 True
9880     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9881     Set feature = InsertComponent("P01a", "block", transform, True)
9882     Remember "0", feature
9883     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9886     doc.ClearSelection2 True
9887     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9888     Set feature = InsertComponent("P02a", "ring", transform, False)
9889     Remember "1", feature
9890     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9893     doc.ClearSelection2 True
9894     AddConfigurationState "second", Array("ring"), "master"
9895     Set feature = lastFeature
9896     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
9902     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9905     doc.ClearSelection2 True
9906     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9907     Set feature = InsertComponent("P01a", "block", transform, True)
9908     Remember "0", feature
9909     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9912     doc.ClearSelection2 True
9913     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9914     Set feature = InsertComponent("P02a", "ring", transform, False)
9915     Remember "1", feature
9916     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
9917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9919     doc.ClearSelection2 True
9920     AddConfigurationState "second", Array("ring"), "second"
9921     Set feature = lastFeature
9922     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
9928     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9931     doc.ClearSelection2 True
9932     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9933     Set feature = InsertComponent("P01a", "block", transform, True)
9934     Remember "0", feature
9935     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9938     doc.ClearSelection2 True
9939     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9940     Set feature = InsertComponent("P02a", "ring", transform, False)
9941     Remember "1", feature
9942     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9945     doc.ClearSelection2 True
9946     AddDisplayStateState "View1", Array("ring"), "Default"
9947     Set feature = lastFeature
9948     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9954     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9957     doc.ClearSelection2 True
9958     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9959     Set feature = InsertComponent("P01a", "block", transform, True)
9960     Remember "0", feature
9961     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9964     doc.ClearSelection2 True
9965     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9966     Set feature = InsertComponent("P02a", "ring", transform, False)
9967     Remember "1", feature
9968     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9971     doc.ClearSelection2 True
9972     AddDisplayStateState "View1", Array("ring"), "View1"
9973     Set feature = lastFeature
9974     Remember "2", feature
End Sub

Private Sub Build95()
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
9995     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9998     doc.ClearSelection2 True
9999     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10001     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10003     doc.GraphicsRedraw2
10004     Set feature = lastFeature
10005     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
10012     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10015     doc.ClearSelection2 True
10016     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
10017     Set feature = InsertComponent("P01a", "block", transform, True)
10018     Remember "0", feature
10019     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
10020     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10022     doc.ClearSelection2 True
10023     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
10024     Set feature = InsertComponent("P02a", "ring", transform, False)
10025     Remember "1", feature
10026     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
10027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10029     doc.ClearSelection2 True
10030     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
10032     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
10034     doc.GraphicsRedraw2
10035     Set feature = lastFeature
10036     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10043     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10046     doc.ClearSelection2 True
10047     StartSketch "XZ", Nothing, 0.0#
10048     p = LocalPoint(0.0#, 0.0#, 0.0#)
10049     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10050     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10052     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10053     EndEntity
10054     Require segment, "Sketch entity creation failed"
10055     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10057     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10059     doc.SketchManager.InsertSketch True
10060     Set feature = NewestFeature()
10061     Remember "axis_circle", feature
10062     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10065     doc.ClearSelection2 True
10066     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10067     Remember "curve", feature
10068     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10069     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10071     doc.ClearSelection2 True
10072     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10073     Remember "profile_plane", feature
10074     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10077     doc.ClearSelection2 True
10078     StartSketchOnFeature Ref("profile_plane")
10079     VerifyProfilePlane
10080     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10081     ProfileCentre p
10082     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10083     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10085     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10086     EndEntity
10087     Require segment, "Sketch entity creation failed"
10088     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10089     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10091     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10093     doc.SketchManager.InsertSketch True
10094     Set feature = NewestFeature()
10095     Remember "profile", feature
10096     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10099     doc.ClearSelection2 True
10100     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10102     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10103     Set feature = Ref("curve")
10104     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10106     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10107     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10114     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10117     doc.ClearSelection2 True
10118     StartSketch "XZ", Nothing, 0.0#
10119     p = LocalPoint(0.0#, 0.0#, 0.0#)
10120     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10121     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10123     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10124     EndEntity
10125     Require segment, "Sketch entity creation failed"
10126     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10128     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10130     doc.SketchManager.InsertSketch True
10131     Set feature = NewestFeature()
10132     Remember "axis_circle", feature
10133     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10136     doc.ClearSelection2 True
10137     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10138     Remember "curve", feature
10139     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10142     doc.ClearSelection2 True
10143     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10144     Remember "profile_plane", feature
10145     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10148     doc.ClearSelection2 True
10149     StartSketchOnFeature Ref("profile_plane")
10150     VerifyProfilePlane
10151     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10152     ProfileCentre p
10153     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10154     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10156     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10157     EndEntity
10158     Require segment, "Sketch entity creation failed"
10159     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10160     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10162     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10164     doc.SketchManager.InsertSketch True
10165     Set feature = NewestFeature()
10166     Remember "profile", feature
10167     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10170     doc.ClearSelection2 True
10171     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10173     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10174     Set feature = Ref("curve")
10175     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10177     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10178     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10185     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10188     doc.ClearSelection2 True
10189     StartSketch "XZ", Nothing, 0.0#
10190     p = LocalPoint(0.0#, 0.0#, 0.0#)
10191     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10192     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10194     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10195     EndEntity
10196     Require segment, "Sketch entity creation failed"
10197     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10199     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10201     doc.SketchManager.InsertSketch True
10202     Set feature = NewestFeature()
10203     Remember "axis_circle", feature
10204     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10207     doc.ClearSelection2 True
10208     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10209     Remember "curve", feature
10210     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10213     doc.ClearSelection2 True
10214     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10215     Remember "profile_plane", feature
10216     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10219     doc.ClearSelection2 True
10220     StartSketchOnFeature Ref("profile_plane")
10221     VerifyProfilePlane
10222     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10223     ProfileCentre p
10224     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10225     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10227     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10228     EndEntity
10229     Require segment, "Sketch entity creation failed"
10230     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10231     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10233     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10235     doc.SketchManager.InsertSketch True
10236     Set feature = NewestFeature()
10237     Remember "profile", feature
10238     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10239     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10241     doc.ClearSelection2 True
10242     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10244     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10245     Set feature = Ref("curve")
10246     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10248     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10249     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10256     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10259     doc.ClearSelection2 True
10260     StartSketch "XZ", Nothing, 0.0#
10261     p = LocalPoint(0.0#, 0.0#, 0.0#)
10262     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10263     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10265     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10266     EndEntity
10267     Require segment, "Sketch entity creation failed"
10268     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10270     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10272     doc.SketchManager.InsertSketch True
10273     Set feature = NewestFeature()
10274     Remember "axis_circle", feature
10275     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10278     doc.ClearSelection2 True
10279     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10280     Remember "curve", feature
10281     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10284     doc.ClearSelection2 True
10285     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10286     Remember "profile_plane", feature
10287     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10290     doc.ClearSelection2 True
10291     StartSketchOnFeature Ref("profile_plane")
10292     VerifyProfilePlane
10293     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10294     ProfileCentre p
10295     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10296     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10298     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10299     EndEntity
10300     Require segment, "Sketch entity creation failed"
10301     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10302     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10304     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10306     doc.SketchManager.InsertSketch True
10307     Set feature = NewestFeature()
10308     Remember "profile", feature
10309     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10312     doc.ClearSelection2 True
10313     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10315     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10316     Set feature = Ref("curve")
10317     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10319     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10320     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10327     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10328     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10330     doc.ClearSelection2 True
10331     StartSketch "XZ", Nothing, 0.0#
10332     p = LocalPoint(0.0#, 0.0#, 0.0#)
10333     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10334     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10336     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10337     EndEntity
10338     Require segment, "Sketch entity creation failed"
10339     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10341     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10343     doc.SketchManager.InsertSketch True
10344     Set feature = NewestFeature()
10345     Remember "axis_circle", feature
10346     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10347     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10349     doc.ClearSelection2 True
10350     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10351     Remember "curve", feature
10352     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10355     doc.ClearSelection2 True
10356     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10357     Remember "profile_plane", feature
10358     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10361     doc.ClearSelection2 True
10362     StartSketchOnFeature Ref("profile_plane")
10363     VerifyProfilePlane
10364     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10365     ProfileCentre p
10366     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10367     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10369     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10370     EndEntity
10371     Require segment, "Sketch entity creation failed"
10372     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10373     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10375     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10377     doc.SketchManager.InsertSketch True
10378     Set feature = NewestFeature()
10379     Remember "profile", feature
10380     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10383     doc.ClearSelection2 True
10384     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10386     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10387     Set feature = Ref("curve")
10388     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10390     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10391     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10398     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10401     doc.ClearSelection2 True
10402     StartSketch "XZ", Nothing, 0.0#
10403     p = LocalPoint(0.0#, 0.0#, 0.0#)
10404     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10405     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10407     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10408     EndEntity
10409     Require segment, "Sketch entity creation failed"
10410     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10412     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10414     doc.SketchManager.InsertSketch True
10415     Set feature = NewestFeature()
10416     Remember "axis_circle", feature
10417     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10420     doc.ClearSelection2 True
10421     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
10422     Remember "curve", feature
10423     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10426     doc.ClearSelection2 True
10427     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10428     Remember "profile_plane", feature
10429     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10432     doc.ClearSelection2 True
10433     StartSketchOnFeature Ref("profile_plane")
10434     VerifyProfilePlane
10435     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10436     ProfileCentre p
10437     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10438     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10440     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10441     EndEntity
10442     Require segment, "Sketch entity creation failed"
10443     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10444     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10446     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10448     doc.SketchManager.InsertSketch True
10449     Set feature = NewestFeature()
10450     Remember "profile", feature
10451     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10454     doc.ClearSelection2 True
10455     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10457     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10458     Set feature = Ref("curve")
10459     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10461     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10462     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10469     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10472     doc.ClearSelection2 True
10473     StartSketch "XZ", Nothing, 0.0#
10474     p = LocalPoint(0.0#, 0.0#, 0.0#)
10475     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10476     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10478     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10479     EndEntity
10480     Require segment, "Sketch entity creation failed"
10481     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10483     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10485     doc.SketchManager.InsertSketch True
10486     Set feature = NewestFeature()
10487     Remember "axis_circle", feature
10488     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
10489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10491     doc.ClearSelection2 True
10492     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
10493     Remember "curve", feature
10494     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10497     doc.ClearSelection2 True
10498     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10499     Remember "profile_plane", feature
10500     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10503     doc.ClearSelection2 True
10504     StartSketchOnFeature Ref("profile_plane")
10505     VerifyProfilePlane
10506     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10507     ProfileCentre p
10508     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10509     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10511     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10512     EndEntity
10513     Require segment, "Sketch entity creation failed"
10514     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10515     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10517     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10519     doc.SketchManager.InsertSketch True
10520     Set feature = NewestFeature()
10521     Remember "profile", feature
10522     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10525     doc.ClearSelection2 True
10526     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10528     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10529     Set feature = Ref("curve")
10530     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10532     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10533     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
10540     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10543     doc.ClearSelection2 True
10544     StartSketch "XZ", Nothing, 0.0#
10545     p = LocalPoint(0.0#, 0.0#, 0.0#)
10546     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
10547     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10549     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
10550     EndEntity
10551     Require segment, "Sketch entity creation failed"
10552     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10554     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10556     doc.SketchManager.InsertSketch True
10557     Set feature = NewestFeature()
10558     Remember "axis_circle", feature
10559     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
10560     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10562     doc.ClearSelection2 True
10563     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
10564     Remember "curve", feature
10565     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
10566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10568     doc.ClearSelection2 True
10569     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
10570     Remember "profile_plane", feature
10571     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
10572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10574     doc.ClearSelection2 True
10575     StartSketchOnFeature Ref("profile_plane")
10576     VerifyProfilePlane
10577     p = ProfileStartLocal(0.01#, 0.0#, 0.0#)
10578     ProfileCentre p
10579     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
10580     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
10582     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
10583     EndEntity
10584     Require segment, "Sketch entity creation failed"
10585     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
10586     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
10588     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10590     doc.SketchManager.InsertSketch True
10591     Set feature = NewestFeature()
10592     Remember "profile", feature
10593     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
10594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10596     doc.ClearSelection2 True
10597     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10599     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
10600     Set feature = Ref("curve")
10601     SelectSweepPath feature
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
10603     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
10604     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
10613     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
10614     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10616     doc.ClearSelection2 True
10617     StartSketch "XZ", Nothing, 0.0#
10618     p = LocalPoint(0.0#, 0.0#, 0.0#)
10619     q = LocalPoint(0.04#, 0.0#, 0.0#)
10620     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10621     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10623     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10624     EndEntity
10625     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10627     segment.ConstructionGeometry = False
10628     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10629     p = LocalPoint(0.04#, 0.0#, 0.0#)
10630     q = LocalPoint(0.04#, 0.0#, 0.005#)
10631     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10632     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10634     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10635     EndEntity
10636     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10638     segment.ConstructionGeometry = False
10639     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10640     p = LocalPoint(0.04#, 0.0#, 0.005#)
10641     q = LocalPoint(0.005#, 0.0#, 0.005#)
10642     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10643     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10645     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10646     EndEntity
10647     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10649     segment.ConstructionGeometry = False
10650     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10651     p = LocalPoint(0.005#, 0.0#, 0.005#)
10652     q = LocalPoint(0.005#, 0.0#, 0.03#)
10653     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10654     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10656     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10657     EndEntity
10658     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10660     segment.ConstructionGeometry = False
10661     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10662     p = LocalPoint(0.005#, 0.0#, 0.03#)
10663     q = LocalPoint(0.0#, 0.0#, 0.03#)
10664     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10665     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10667     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10668     EndEntity
10669     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10671     segment.ConstructionGeometry = False
10672     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
10673     p = LocalPoint(0.0#, 0.0#, 0.03#)
10674     q = LocalPoint(0.0#, 0.0#, 0.0#)
10675     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
10676     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
10678     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
10679     EndEntity
10680     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
10682     segment.ConstructionGeometry = False
10683     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
10685     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
10687     doc.SketchManager.InsertSketch True
10688     Set feature = NewestFeature()
10689     Remember "0", feature
10690     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
10691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10693     doc.ClearSelection2 True
10694     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
10696     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
10698     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
10699     Remember "1", feature
10700     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
10701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10703     doc.ClearSelection2 True
10704     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
10705     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
10707     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
10708     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
10713     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
10714     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
10716     doc.ClearSelection2 True
10717     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
10718     Set feature = doc
10719     Remember "0", feature
End Sub
