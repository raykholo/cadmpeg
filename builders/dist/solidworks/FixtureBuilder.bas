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

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long, attempt As Long
    Dim oldStep As Long, fs As Object, shellApp As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
122     On Error GoTo Fatal
123     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
125     Set app = Application.SldWorks
    ' Ask once (a launcher macro normally sets RunMode first); the answer is remembered.
127     If Len(GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "")) = 0 Then
128         If MsgBox("Build only the recipes that haven't built yet on this SolidWorks version? (No = build everything)", vbYesNo + vbQuestion + vbDefaultButton1) = vbYes Then
129             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left"
        Else
131             SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "RunMode", "full"
        End If
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
135     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
136     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
138     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
140     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
141     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
143     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
145     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
146     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
148     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
150     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
151     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
153     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
155     revision = app.RevisionNumber()
156     pieces = Split(revision, ".")
157     swMajor = CLng(pieces(0))
158     version = CStr(CLng(pieces(0)) + 1992)
159     build = "0"
160     If UBound(pieces) > 0 Then
161         build = pieces(1)
162         For i = 2 To UBound(pieces)
163             build = build & "-" & pieces(i)
        Next i
    End If
166     target = OUTPUT_FOLDER
167     Set fs = CreateObject("Scripting.FileSystemObject")
168     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
171         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
173         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
176     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
178     folder = fs.BuildPath(target, root)
179     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
181     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
182         attempt = attempt + 1
183         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
185         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
188     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
190     oldStep = app.GetUserPreferenceIntegerValue(78)
191     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
193     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
194     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
196     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
197     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
198     Set skipBuilt = CreateObject("Scripting.Dictionary")
199     runBuild = build
200     If GetSetting("DutchmanFixtures", "SolidWorksBuilder", "RunMode", "left") = "full" Then
201         AppendLog folder, "setup", "run mode", 0, 0, "run mode: full"
    Else
203         FindBuilt target, root, version, build
204         ResolveSkips folder
    End If
206     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
208         If skipBuilt.Exists(DesignId(i)) Then
209             RecordSkipped DesignId(i), CStr(skipBuilt(DesignId(i))), folder, version, build
        Else
211             RunDesign i, folder, version, build, CLng(pieces(0))
        End If
    Next i
214     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped_built=" & CStr(CountStatus("skipped_built"))
216     Set shellApp = CreateObject("WScript.Shell")
217     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
221     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
222     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
223     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
226     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
227     On Error Resume Next
228     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
229     Resume Cleanup
Cleanup:
231     On Error Resume Next
232     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
234     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
235     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
236     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
238     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
239     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
240     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
242     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
243     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
244     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
246     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
247     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
248     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
250     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
251     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
252     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
262     On Error GoTo Failed
263     Set doc = Nothing
264     Set loadedDocs = Nothing
265     started = Timer
266     identity = DesignId(index)
267     currentIdentity = identity
268     Set mitigations = CreateObject("Scripting.Dictionary")
269     Set primaryFailures = CreateObject("Scripting.Dictionary")
270     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
271     matrixLogged = False
272     drivenCount = 0
273     Set widthDimension = Nothing
274     apiInputs = "": callInputs = ""
275     stepLabel = identity & ": preflight"
276     status = "failed"
277     files = "[]"
278     currentFolder = folder
279     message = Unsupported(index)
280     If Len(message) = 0 Then message = MissingDependency(index, folder)
281     If Len(message) = 0 Then message = VersionGate(index, major)
282     If major < 26 Then message = "needs SolidWorks 2018+"
283     If Len(message) > 0 Then
284         status = "not_scripted"
285         GoTo Finished
    End If
287     Set refs = CreateObject("Scripting.Dictionary")
288     Set components = CreateObject("Scripting.Dictionary")
289     Set stateChecks = New Collection
290     Set loadedDocs = New Collection
291     Set lastFeature = Nothing
292     If IsDrawing(index) Then
293         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
295         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
297         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
298         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
299         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
301         loadedDocs.Add model.GetTitle()
    Else
303         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
306     Set doc = app.NewDocument(template, 0, 0#, 0#)
307     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
309     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
311     oldFeatureErrors = doc.ShowFeatureErrorDialog
312     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
314     doc.ShowFeatureErrorDialog = False
315     BuildDesign index
316     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
318         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
320     VerifyEquations
321     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
322     Set fs = CreateObject("Scripting.FileSystemObject")
323     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
324     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
325     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
327     SaveFile fs.BuildPath(folder, native)
328     If IsDrawing(index) Then
329         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
331         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
333         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
335         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
338     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
340         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
342         app.CloseDoc doc.GetTitle()
343         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
345         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
347     status = "ok"
348     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
349     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
352     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
353     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
354     status = "failed"
355     files = "[]"
356     Resume Finished
Finished:
358     On Error GoTo ReportFailed
359     priorRows = resultRows
360     If Len(priorRows) > 0 Then priorRows = priorRows & ","
361     GoSub PersistRow
362     On Error GoTo CleanupFailed
363     EndEntity
364     If status <> "ok" Then
365         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
367         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
369         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
371         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
373         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
375         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
377     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
379         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
381         app.CloseDoc doc.GetTitle()
    End If
383     Set doc = Nothing
384     If Not loadedDocs Is Nothing Then
385         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
387             app.CloseDoc CStr(title)
        Next title
    End If
390     Set loadedDocs = Nothing
391     On Error GoTo ReportFailed
392     GoSub PersistRow
393     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
394     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
397     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
398     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
399     status = "failed"
400     files = "[]"
401     GoSub PersistRow
402     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
405     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
407     elapsed = Timer - started
408     If elapsed < 0 Then elapsed = elapsed + 86400#
409     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
413     resultRows = priorRows & resultRow
414     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
415     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
420     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
422     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
424     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
426     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
428     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
430     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
432     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
438     i = 1
439     Do While i <= Len(row)
440         c = Mid$(row, i, 1)
441         If c = "{" Then
442             depth = depth + 1
        ElseIf c = "}" Then
444             depth = depth - 1
        ElseIf c = Chr$(34) Then
446             token = ""
447             i = i + 1
448             Do While i <= Len(row)
449                 c = Mid$(row, i, 1)
450                 If c = "\" Then
451                     i = i + 1
452                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
454                     Exit Do
                Else
456                     token = token & c
                End If
458                 i = i + 1
            Loop
460             j = i + 1
461             Do While j <= Len(row) And Mid$(row, j, 1) = " "
462                 j = j + 1
            Loop
464             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
465             If isKey And token = key Then
466                 j = j + 1
467                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
468                     j = j + 1
                Loop
470                 If Mid$(row, j, 1) = Chr$(34) Then
471                     j = j + 1
472                     Do While j <= Len(row)
473                         c = Mid$(row, j, 1)
474                         If c = "\" Then
475                             j = j + 1
476                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
478                             Exit Do
                        Else
480                             JsonRowValue = JsonRowValue & c
                        End If
482                         j = j + 1
                    Loop
                End If
485                 Exit Function
            End If
        End If
488         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
496     Set fs = CreateObject("Scripting.FileSystemObject")
497     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
499     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
501         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
503             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
504                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
506                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
507                 depth = 0: inString = False
508                 For i = 1 To Len(text)
509                     c = Mid$(text, i, 1)
510                     If inString Then
511                         If c = "\" Then
512                             i = i + 1
                        ElseIf c = Chr$(34) Then
514                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
517                         inString = True
                    ElseIf c = "{" Then
519                         depth = depth + 1
520                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
522                         depth = depth - 1
523                         If depth = 0 Then
524                             row = Mid$(text, start, i - start + 1)
525                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
527                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
534     On Error GoTo 0
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
540     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
542         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
544     If found = 0 Then
545         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
546         Exit Sub
    End If
548     Do
549         changed = False
550         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
552             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
553                 parts = Split(DependencyIds(i), ",")
554                 For k = 0 To UBound(parts)
555                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
557                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
559                         skipBuilt.Remove dependency
560                         rebuilt = rebuilt & " " & dependency
561                         found = found - 1
562                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
568     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
569     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
573     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
578     currentIdentity = identity
579     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
581     If Len(resultRows) > 0 Then resultRows = resultRows & ","
582     resultRows = resultRows & row
583     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
584     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
589     needle = """status"":" & Quote(status) & ",""error"""
590     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
596     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
597     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
602     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
604     TryTopologySelect = topology.Select4(appendSelection, data)
605     Exit Function
Failed:
607     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
612     If swMajor < 34 And Not always Then Exit Sub
613     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
614     mitigations(itemName) = mitigations(itemName) + 1
615     If primaryFailed Then
616         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
617         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
618         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
624     For Each itemName In mitigations.Keys
625         If Len(entries) > 0 Then entries = entries & " "
626         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
627         If primaryFailures.Exists(itemName) Then
628             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
631     If Len(entries) = 0 Then entries = "none"
632     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
637     For Each itemName In mitigations.Keys
638         If Len(entries) > 0 Then entries = entries & ","
639         counts = "{""count"":" & CStr(mitigations(itemName))
640         If primaryFailures.Exists(itemName) Then
641             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
643         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
645     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
650     channel = FreeFile
651     Open folder & "\FixtureBuilder.log" For Append As #channel
652     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
655     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
660     Set fs = CreateObject("Scripting.FileSystemObject")
661     If Len(tried) > 0 Then tried = tried & "; "
662     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
664     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
671     Set fs = CreateObject("Scripting.FileSystemObject")
672     Select Case kind
        Case "part"
674             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
676             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
678             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
680     If Len(override) > 0 Then
681         candidate = TryTemplate(override, tried)
682         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
685     defaultTemplate = app.GetUserPreferenceStringValue(preference)
686     If Len(defaultTemplate) > 0 Then
687         candidate = TryTemplate(defaultTemplate, tried)
688         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
691     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
693     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
695     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
697     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
699     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
701     extension = fs.GetExtensionName(filename)
702     For Each folder In Split(folders, ";")
703         folder = Trim$(CStr(folder))
704         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
706             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
707             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
709             match = fs.BuildPath(folder, "*." & extension)
710             If Len(tried) > 0 Then tried = tried & "; "
711             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
713             If fs.FolderExists(folder) Then
714                 match = Dir$(match)
715                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
717                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
718                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
719                     match = Dir$()
                Loop
            End If
        End If
    Next folder
724     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
728     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
734     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
735     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
741     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
743     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
745     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
747     Set manager = doc.Extension.CustomPropertyManager("")
748     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
750         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
752         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
755     configs = doc.GetConfigurationNames()
756     If Not IsEmpty(configs) Then
757         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
759             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
760             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
762                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
764                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
772     text = Replace(text, "\", "\\")
773     text = Replace(text, Chr$(34), "\" & Chr$(34))
774     text = Replace(text, vbCr, "\r")
775     text = Replace(text, vbLf, "\n")
776     text = Replace(text, vbTab, "\t")
777     For code = 0 To 31
778         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
780     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
785     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
786     Set regex = CreateObject("VBScript.RegExp")
787     regex.Global = True
788     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
789     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
794     Set stream = CreateObject("ADODB.Stream")
795     stream.Type = 2
796     stream.Charset = "utf-8"
797     stream.Open
798     stream.WriteText text
799     stream.Position = 0
800     stream.Type = 1
801     stream.Position = 3
802     Set binaryStream = CreateObject("ADODB.Stream")
803     binaryStream.Type = 1
804     binaryStream.Open
805     stream.CopyTo binaryStream
806     binaryStream.SaveToFile path, 2
807     binaryStream.Close
808     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
812     If itemName = "last" Then
813         Set Ref = lastFeature
    Else
815         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
820     Require feature, "Feature API returned no feature"
821     Set lastFeature = feature
822     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
824     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
828     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
832     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
838     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
840     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
842     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
845     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
847     If TypeOf entity Is SldWorks.SketchSegment Then
848         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
850         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
852         Set topology = entity
853         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
857             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
858             selected = TryTopologySelect(topology, appendSelection, data)
859             afterSelect = before
860             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
862                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
863                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
864                 If Select4Grew(appendSelection, before, afterSelect) Then
865                     RecordMitigation "select4-false-but-selected", True
866                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
867                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
872             selected = topology.Select4(appendSelection, data)
        End If
874         If Not selected Then
875             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
876             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
878             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
879                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
881             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
889     If appendSelection Then
890         Select4Grew = (after = before + 1)
    Else
892         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
901     If Not appendSelection Then Exit Function
902     RecordMitigation "multiselect2-append-count", True
903     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
904     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
905     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
906     If after <> before + 1 Then Exit Function
907     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
908     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
914     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
915     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
916     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
917     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
924     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
926     bodies = PartDocument(doc).GetBodies2(0, False)
927     If Not IsEmpty(bodies) Then
928         For Each body In bodies
929             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
931                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
934                 entities = body.GetEdges()
            End If
936             If Not IsEmpty(entities) Then
937                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
939                     closeFlag = entity.GetClosestPointOn(x, y, z)
940                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
941                     matches = False
942                     If distance <= 0.0000001 ^ 2 Then
943                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
945                             normal = entity.Normal
946                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
949                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
951                             tangent = curve.Evaluate2(closeFlag(3), 1)
952                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
953                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
956                     If matches Then
957                         count = count + 1
958                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
964     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
970     doc.ClearSelection2 True
971     If Not face Is Nothing Then
972         sketchPlane = "face"
973         Pick face, False, 0
    Else
975         sketchPlane = plane
976         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
978         Set feature = doc.FirstFeature()
979         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
981             If feature.GetTypeName2() = "RefPlane" Then
982                 If count = wanted Then Exit Do
983                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
986             Set feature = feature.GetNextFeature()
        Loop
988         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
990         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
991         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
993             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
994             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
996             doc.ClearSelection2 True
997             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
999             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1003     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1005     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1010     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1012     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1013     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1014     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1016     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1018     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1019     Require active, "Assembly activation failed"
1020     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1022     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1023     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1025     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1026     Set components(itemName) = component
1027     Ground component, grounded
1028     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1033     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1035     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1036     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1038         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1041         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1047     Set assemblyDoc = doc
1048     On Error GoTo Failed
1049     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1051     Set doc = component.GetModelDoc2()
1052     Require doc, "Component model is not loaded"
1053     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1054     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1056     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1057     Require ComponentGeom, "Component entity mapping failed"
1058     Exit Function
Failed:
1060     message = "(line " & CStr(Erl) & "): " & Err.Description
1061     Set doc = assemblyDoc
1062     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1068     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1069     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1073         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1075         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1076         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1077         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1078         upper = 0#
1079         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1081         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1082         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1085     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1086     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1096     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1098     bodies = PartDocument(doc).GetBodies2(0, False)
1099     If Not IsEmpty(bodies) Then
1100         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1102             entities = body.GetFaces()
1103             If Not IsEmpty(entities) Then
1104                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1106                     closeFlag = entity.GetClosestPointOn(x, y, z)
1107                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1109                         Set surface = entity.GetSurface()
1110                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1112                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1114                                 params = surface.CylinderParams
1115                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1116                                 If length > 0 Then
1117                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1118                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1119                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1120                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1121                                     If size > 0.000000001 Then
1122                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1123                                             count = count + 1
1124                                             Set CylinderFace = entity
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
1135     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1140     Set assemblyDoc = doc
1141     On Error GoTo Failed
1142     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1144     Set doc = component.GetModelDoc2()
1145     Require doc, "Component model is not loaded"
1146     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1147     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1149     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1150     Require ComponentCylinderGeom, "Component entity mapping failed"
1151     Exit Function
Failed:
1153     message = "(line " & CStr(Erl) & "): " & Err.Description
1154     Set doc = assemblyDoc
1155     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1164     box = component.GetBox(False, False)
1165     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1166     If nx <> 0 Then
1167         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1169         index = 1: sign = ny: plane = py
    Else
1171         index = 2: sign = nz: plane = pz
    End If
1173     a = sign * (box(index) - plane)
1174     b = sign * (box(index + 3) - plane)
1175     low = a: high = b
1176     If b < a Then
1177         low = b: high = a
    End If
1179     centre = (low + high) / 2
1180     If wantOutside Then
1181         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1183         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1185     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1192     Set surface = entity.GetSurface()
1193     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1195     params = surface.CylinderParams
1196     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1197     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1202     For Each item In values
1203         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1209     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1211     For Each key In components.Keys
1212         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1214         map(CStr(key)) = CStr(component.Name2)
    Next key
1216     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1227     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1228         RecordMitigation "showconfiguration-already-active", False, True
1229         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1232     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1234     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1235     If nowActive = configName Then
1236         If Not shown Then
1237             RecordMitigation "showconfiguration-false-but-active", True, True
1238             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1240         Exit Sub
    End If
1242     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1251     Set configManager = doc.ConfigurationManager
1252     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1254     existing = doc.GetConfigurationNames()
1255     If Not IsEmpty(existing) Then
1256         For Each item In existing
1257             If Len(names) > 0 Then names = names & ", "
1258             names = names & CStr(item)
1259             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1263     Set config = configManager.ActiveConfiguration
1264     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1266     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1269     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1270     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1272     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1274     If config.Name <> configName Then
1275         RecordMitigation "configuration-activate-after-add", True, True
1276         ActivateConfiguration doc, configName, "the new configuration"
1277         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1279     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1282         instance = CStr(components(CStr(item)).Name2)
1283         statuses = ""
1284         For attempt = 0 To 1
1285             If attempt = 1 Then
1286                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1288                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1291             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1293             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1294             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1295             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1297             status = component.SetSuppression2(0)
1298             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1299             If status = swSuppressionChangeOk Then
1300                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1301                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1302                 Exit For
            End If
        Next attempt
1305         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1307     wanted = master
1308     If requestedActive <> "master" Then wanted = configName
1309     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1311     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1313     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1314     Set entry = CreateObject("Scripting.Dictionary")
1315     entry("kind") = "configuration"
1316     entry("master") = master
1317     entry("name") = configName
1318     entry("active") = wanted
1319     entry("targets") = targets
1320     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1322     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1330     Set configManager = doc.ConfigurationManager
1331     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1333     Set config = configManager.ActiveConfiguration
1334     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1336     states = config.GetDisplayStates()
1337     If Not IsEmpty(states) Then
1338         For Each item In states
1339             If Len(names) > 0 Then names = names & ", "
1340             names = names & CStr(item)
1341             defaultState = CStr(item)
1342             count = count + 1
        Next item
    End If
1345     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1346     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1348     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1350     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1351     For Each item In targets
1352         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1354         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1356         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1358             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1360             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1362             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1363             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1366     wanted = defaultState
1367     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1369     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1370     Set entry = CreateObject("Scripting.Dictionary")
1371     entry("kind") = "display_state"
1372     entry("default") = defaultState
1373     entry("name") = stateName
1374     entry("active") = wanted
1375     entry("targets") = targets
1376     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1378     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1383     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1385     everyComponent = AssemblyDocument(model).GetComponents(True)
1386     If Not IsEmpty(everyComponent) Then
1387         For Each item In everyComponent
1388             Set component = item
    stepLabel = currentIdentity & ": Name2"
1390             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1393     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1401     existing = model.GetConfigurationNames()
1402     For Each item In existing
1403         If Len(names) > 0 Then names = names & ", "
1404         names = names & CStr(item)
1405         count = count + 1
1406         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1408     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1410     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1412     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1414     active = config.Name
1415     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1416     Set instanceMap = entry("components")
1417     For Each item In existing
1418         ActivateConfiguration model, CStr(item), "saved configuration"
1419         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1421         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1423             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1424             Set component = parts(CStr(instanceMap(label)))
1425             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1427             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1430     ActivateConfiguration model, active, "saved configuration (reactivating)"
1431     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1436     Set parts = SavedComponents(model)
1437     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1439     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1441         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1442         Set component = parts(CStr(instanceMap(label)))
1443         expected = swComponentVisible
1444         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1446         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1454     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1456     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1458     states = config.GetDisplayStates()
1459     For Each item In states
1460         If Len(names) > 0 Then names = names & ", "
1461         names = names & CStr(item)
1462         count = count + 1
1463         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1465     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1467     CheckVisibility model, entry, CStr(entry("active"))
1468     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1470         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1471         CheckVisibility model, entry, CStr(item)
    Next item
1473     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1480     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1481     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1482     Require model, "The saved assembly could not be reopened to read its states back"
1483     On Error GoTo Failed
1484     For Each entry In stateChecks
1485         If Len(report) > 0 Then report = report & "; "
1486         If CStr(entry("kind")) = "configuration" Then
1487             report = report & ReadBackConfiguration(model, entry)
        Else
1489             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1493     app.CloseDoc model.GetTitle()
1494     CheckSavedStates = "saved file read back: " & report
1495     Exit Function
Failed:
1497     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1499     app.CloseDoc model.GetTitle()
1500     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1505     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1507     Set feature = doc.FirstFeature()
1508     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1510         If feature.GetTypeName2() = "RefPlane" Then
1511             If count = wanted Then Exit Do
1512             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1515         Set feature = feature.GetNextFeature()
    Loop
1517     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1519     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1521     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1522     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1524         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1525         Require feature, "Reference plane failed"
1526         Set feature = NewestFeature()
    End If
1528     Require feature, "Reference plane failed"
1529     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1535     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1537     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1539     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1540     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1542     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1544     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1546     doc.ClearSelection2 True
1547     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1549     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1550     Set WorldAxis = NewestFeature()
1551     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1557     Set vertex = edge.GetStartVertex()
1558     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1560     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1562     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1563     For i = 0 To 1
1564         Set vertex = vertices(i)
1565         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1567         point = vertex.GetPoint()
1568         If PointDistance(point, startPoint) <= 0.0000001 Then
1569             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1571             radii(i) = endRadius
        Else
1573             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1576     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1577     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1581     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1587     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1588     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1590     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1595     ReDim result(LBound(values) To UBound(values))
1596     For i = LBound(values) To UBound(values)
1597         result(i) = CDbl(values(i))
    Next i
1599     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1604     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1606     Set point = app.GetMathUtility().CreatePoint(coordinates)
1607     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1609     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1611     Set point = point.MultiplyTransform(sketchTransform)
1612     Require point, "Math point transform failed"
1613     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1616         values = point.ArrayData
1617         RecordMitigation "arraydata-copy-always"
1618         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1619             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1621             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1625         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1636     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1637     matrix = TransformValues(sketchTransform)
1638     If Not MatrixUsable(matrix) Then Exit Function
1639     localValues = MatrixPoint(matrix, x, y, z)
1640     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1641     RecordMitigation "localpoint-arraydata-mismatch"
1642     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1645     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1654     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1655     If planar Then
1656         mapped = PlaneMap(x, y, z)
1657         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1658             RecoverLocalPoint = mapped
1659             Exit Function
        End If
    End If
1662     RecordMitigation "localpoint-zero-detected"
1663     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1664     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1665     If Not matrixLogged Then
1666         If IsArray(matrix) Then
1667             note = note & " matrix=" & NumberList(matrix)
        Else
1669             note = note & " matrix=unavailable"
        End If
1671         matrixLogged = True
    End If
1673     If MatrixUsable(matrix) Then
1674         localValues = MatrixPoint(matrix, x, y, z)
1675         If planar Then
1676             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1677                 RecordMitigation "localpoint-matrix-mismatch"
1678                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1679                 localValues = Empty
            End If
        End If
1682         If IsArray(localValues) Then
1683             RecordMitigation "localpoint-matrix"
1684             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1685             RecoverLocalPoint = localValues
1686             Exit Function
        End If
    End If
1689     If planar Then
1690         RecordMitigation "localpoint-planemap"
1691         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1692         RecoverLocalPoint = mapped
1693         Exit Function
    End If
1695     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1696     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1702     On Error GoTo Failed
1703     TransformValues = sketchTransform.ArrayData
1704     Exit Function
Failed:
1706     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1712     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1722     If Not IsArray(matrix) Then Exit Function
1723     first = LBound(matrix)
1724     If UBound(matrix) - first < 12 Then Exit Function
1725     For i = 0 To 12
1726         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1728     For i = 0 To 2
1729         For j = 0 To 2
1730             dot = 0#
1731             For k = 0 To 2
1732                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1734             expected = 0#
1735             If i = j Then expected = 1#
1736             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1739     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1745     first = LBound(matrix)
1746     scaleFactor = CDbl(matrix(first + 12))
1747     For j = 0 To 2
1748         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1750     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1755     For i = LBound(values) To UBound(values)
1756         If i > LBound(values) Then text = text & ","
1757         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1759     NumberList = text
End Function

Private Sub BeginEntity()
1763     If swMajor < 34 Then Exit Sub
1764     oldAddToDB = doc.SketchManager.AddToDB
1765     entityModeSaved = True
1766     doc.SketchManager.AddToDB = True
1767     RecordMitigation "addtodb-always"
1768     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1772     If Not entityModeSaved Then Exit Sub
1773     doc.SketchManager.AddToDB = oldAddToDB
1774     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1780     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1782     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1784     Set display = doc.AddDimension2(x, y, z)
1785     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1787     Set value = display.GetDimension2(0)
1788     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1790     value.SystemValue = size
1791     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
1798     Set equations = doc.GetEquationMgr()
1799     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
1801     index = equations.Add2(equations.GetCount(), text, True)
1802     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
1808     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
1810     text = """" & target.FullName & """ = " & rightSide
1811     AddEquation text
1812     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
1813     Set drivenDimensions(drivenCount) = target
1814     drivenExpected(drivenCount) = expected
1815     drivenLabels(drivenCount) = label & ": " & text
1816     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
1821     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
1823         measured = drivenDimensions(i).SystemValue
1824         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1832     Set feature = doc.FeatureByPositionReverse(0)
1833     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1835         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1837     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1843     Set feature = doc.FirstFeature()
1844     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1846         If feature.GetTypeName2() = wanted Then
1847             Set FindFeature = feature
1848             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1851         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1857     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1858     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1864     bodies = SolidBodies()
1865     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1867         properties = body.GetMassProperties(1#)
1868         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1870     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1877     direction(axisIndex) = side
1878     bodies = SolidBodies()
1879     first = True
1880     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1882         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1883         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1888         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1889         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1895     measured = MeasuredVolume()
1896     tolerance = 0.0001 * Abs(expected)
1897     If tolerance < 0.05 Then tolerance = 0.05
1898     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1899     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1904     measured = MeasuredExtreme(axisIndex, side)
1905     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1906     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1907     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1912     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1913     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1914     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1919     Set feature = FindFeature("SheetMetal")
1920     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1922     Set sheetData = feature.GetDefinition()
1923     Require sheetData, "Sheet-Metal feature data unavailable"
1924     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1929             Set allowance = sheetData.GetCustomBendAllowance()
1930             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1932             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1934             measured = allowance.KFactor
    End Select
1936     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1937     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1941     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1942     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
1948     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1950         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1951         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1953         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1955         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
1958     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1960     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
1961     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
1971     baseRoute = ""
1972     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
1973     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1974     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1976     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
1977     If Not feature Is Nothing Then
1978         baseRoute = "insert"
1979         Set BaseFlangeFeature = feature
1980         Exit Function
    End If
1982     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
1986     RecordMitigation "baseflange-doc-example", True, True
1987     PrepareBaseFlange profileFeature, kFactor, False
1988     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1990     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
1991     If Not feature Is Nothing Then
1992         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
1994         Set sheet = FindFeature("SheetMetal")
1995         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
1997         Set sheetData = sheet.GetDefinition()
1998         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2000         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2002         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2004         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2006         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2008         sheetData.ReleaseSelectionAccess
2009         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2010         baseRoute = "insert"
2011         Set BaseFlangeFeature = feature
2012         Exit Function
    End If
2014     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2016     RecordMitigation "baseflange-featuredata", True, True
2017     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2018     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2020     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2021     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2023     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2025     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2028     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2030         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2032         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2035         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2038     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2040     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2042     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2044     Set feature = doc.FeatureManager.CreateFeature(baseData)
2045     If Not feature Is Nothing Then
2046         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2047         baseRoute = "featuredata"
2048         Set BaseFlangeFeature = feature
2049         Exit Function
    End If
2051     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2052     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2058     Set flange = FindFeature("SMBaseFlange")
2059     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2061     Set baseFlangeData = flange.GetDefinition()
2062     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2064     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2065     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2067         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2069         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2072         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2074         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2077     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2079     baseFlangeData.ReleaseSelectionAccess
2080     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2081     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2086     near = MeasuredExtreme(axisIndex, -side)
2087     far = MeasuredExtreme(axisIndex, side)
2088     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2089         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2091         BaseFlangeSide = "wrong"
    Else
2093         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2098     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2103     doc.EditUndo2 1
2104     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2113     Set profileFeature = lastFeature
2114     Require profileFeature, "Base flange profileFeature sketch missing"
2115     origin = planeOffset * 1000#
2116     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2118     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2119     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2120     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2121     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2123         RecordMitigation "baseflange-thicken-reverse", True, True
2124         BaseFlangeUndo
2125         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2126         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2127         If verdict = "ok" Then
2128             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2130             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2133             RecordMitigation "baseflange-reverse-direction", True, True
2134             BaseFlangeUndo
2135             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2136             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2137             If verdict = "ok" Then
2138                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2140                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2143                 RecordMitigation "baseflange-modify-reverse", True, True
2144                 BaseFlangeUndo
2145                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2146                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2147                 For Each member In Array("ReverseThickness", "ReverseDirection")
2148                     If verdict = "ok" Then Exit For
2149                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2150                     FlipBuiltBaseFlange CStr(member), tried
2151                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2152                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2153                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2154                         FlipBuiltBaseFlange CStr(member), tried
2155                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2158                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2159                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2163     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2164     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2173     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2175     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2176     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2178     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2180     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2182     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2184     Set profileSketch = doc.SketchManager.ActiveSketch
2185     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2187     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2188     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2189     If IsArray(spanStart) Then
2190         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2191         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2192         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2196         doc.ClearSelection2 True
2197         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2199         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2201         segments = profileSketch.GetSketchSegments()
2202         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2203         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2205         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2207         Set endPoint = profileLine.GetEndPoint2()
2208         Require startPoint, "Converted flange edge has no start point"
2209         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2211         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2213         pb = Array(endPoint.X, endPoint.Y, 0#)
2214         count = 4
    End If
2216     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2217     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2218     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2219     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2220     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2221     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2222     For i = 0 To count - 2
2223         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2224         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2226         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2227         EndEntity
2228         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2231     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2233     doc.SketchManager.InsertSketch True
2234     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2238     Set flangeEdges(0) = edge
2239     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2240     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2248     ReDim edges(count - 1)
2249     ReDim sketches(count - 1)
2250     For i = 0 To count - 1
2251         Set edges(i) = flangeEdges(i)
2252         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2255     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2256     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2257     edgeList = edges
2258     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2260     result = flangeData.AddEdges(edgeList, sketchList)
2261     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2263     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2265     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2267     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2269     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2271     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2273     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2275     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2277     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2279     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2281     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2282     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2284         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2286         flangeData.UseReliefRatio = (reliefMode = 1)
2287         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2289             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2292             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2294             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2298     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2299     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2301     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2302     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2304     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2305     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2306         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2308     Set FlangeFeature = feature
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2318     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2320     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2322     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2323     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2325     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2327     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2328     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2332         RecordMitigation "corner-relief-body-scope", True, True
2333         bodyList = SolidBodies()
2334         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2335         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2337         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2339         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2340         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2341         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2342         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2344         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2345         If reliefError = swCornerReliefError_InvalidBody Then
2346             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2348             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2349             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2351             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2353         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2355     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2356     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2357     For index = LBound(corners) To UBound(corners)
2358         Set cornerItem = corners(index)
2359         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2361             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2363             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2365             cornerItem.SlotWidth = sizeValue
        End If
    Next index
2368     For index = 0 To UBound(corners) - LBound(corners)
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2370         reliefError = cornerData.GetCornerAtIndex(index, holder)
2371         If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2372         Set cornerItem = holder
2373         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": SlotLength"
2375             If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
        End If
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2379     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2380     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2381     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2391     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2393     b = edge.GetEndVertex().GetPoint()
2394     length = PointDistance(a, b)
2395     If kind = "width" Then
2396         If PointDistance(corner, b) < 0.000000001 Then
2397             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2399             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2401         startAt = firstValue: endAt = firstValue + secondValue
    Else
2403         k = 0
2404         For i = 1 To 2
2405             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2407         If b(k) < a(k) Then
2408             swap = a: a = b: b = swap
        End If
2410         startAt = firstValue: endAt = length - secondValue
    End If
2412     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2413     For i = 0 To 2
2414         unit(i) = (b(i) - a(i)) / length
2415         startPoint(i) = a(i) + unit(i) * startAt
2416         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2418     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2425     first = LBound(matrix)
2426     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2427     length = Sqr(du * du + dv * dv)
2428     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2429     nu = -dv / length: nv = du / length
2430     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2431     If component * side < 0 Then
2432         nu = -nu: nv = -nv: component = -component
    End If
2434     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2435     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long) As Object
    ' Point and lengths in metres. A hem folded away from the requested side is
    ' deleted once and rebuilt with Reverse; the side is measured, not assumed.
    Dim feature As Object, attempt As Long, reverseSide As Boolean, before As Double, grew As Boolean, after As Double, measuredText As String
2442     before = MeasuredExtreme(hemAxis, 1)
2443     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2445         doc.ClearSelection2 True
2446         Pick Geom("edge", x, y, z, dx, dy, dz), False, 0
2447         callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap))
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2449         Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2450         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
2451         after = MeasuredExtreme(hemAxis, 1)
2452         If Len(measuredText) > 0 Then measuredText = measuredText & ", "
2453         measuredText = measuredText & "Reverse=" & CStr(reverseSide) & ": " & Replace(Format$(after, "0.0000"), ",", ".") & " mm"
2454         grew = after > before + 0.001
2455         If grew = (hemSide > 0) Then Exit For
2456         If attempt = 1 Then Err.Raise 5, , "Hem folded away from the requested side with both Reverse values (" & callInputs & "); the " & Mid$("XYZ", hemAxis + 1, 1) & "+ extreme of the body was " & Replace(Format$(before, "0.0000"), ",", ".") & " mm before the hem and, after it, " & measuredText & " (a hem toward the requested side must " & IIf(hemSide > 0, "raise", "leave") & " it by more than 0.001 mm)"
2457         RecordMitigation "hem-reverse-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2459         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2461         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side hem selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2463         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the hem folded the wrong way"
2464         reverseSide = True
    Next attempt
2466     If reverseSide Then fallbackSuccesses("hem-reverse-retry") = fallbackSuccesses("hem-reverse-retry") + 1
    stepLabel = currentIdentity & ": GetTypeName2"
2468     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2469     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2474     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2475     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2476         RecordMitigation "hem-edge-at-flange-top", False, True
2477         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2482     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2492     matrix = view.ModelToViewTransform.ArrayData
2493     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2494     first = LBound(matrix)
2495     For i = 0 To 5
2496         ones = 0
2497         zeros = 0
2498         For j = 0 To 2
2499             If i < 3 Then
2500                 value = CDbl(matrix(first + 3 * i + j))
            Else
2502                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2504             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2505             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2507         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2509     For i = 0 To 2
2510         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2517     first = LBound(matrix)
2518     For j = 0 To 2
2519         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2521     For i = 0 To 2
2522         For j = 0 To 2
2523             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2526     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2530     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2538     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2543     For i = 0 To 2
2544         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2546     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2552     stored = record(key)
2553     If convert = 0 Then
2554         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2556         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2567     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2569     matrix = view.ModelToViewTransform.ArrayData
2570     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2572     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2573     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2574     Set found = New Collection
2575     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2577         Set curve = entity.GetCurve()
2578         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2580             If curve.IsLine() Then
2581                 Set record = CreateObject("Scripting.Dictionary")
2582                 record("kind") = "line"
2583                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2585                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2587                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2589                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2592                 parameters = curve.CircleParams
2593                 Set record = CreateObject("Scripting.Dictionary")
2594                 record("kind") = "circle"
2595                 Set record("entity") = entity
2596                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2598                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2603     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2604     chosen = -1
2605     For convert = 0 To 1
2606         ok = True
2607         For Each record In found
2608             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2609             If record("kind") = "line" Then
2610                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2613         If ok Then
2614             chosen = convert
2615             Exit For
        End If
    Next convert
2618     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2619     spaceName = IIf(chosen = 0, "model", "view")
2620     For Each record In found
2621         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2622         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2624     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2630     For Each record In records
2631         If record("kind") = "line" Then
2632             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2633                 Set PlanSingle = record
2634                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2643     For Each record In records
2644         If record("kind") = "circle" Then
2645             If NearFlat(record("a"), point) Then
2646                 Set PlanReference = record
2647                 Exit Function
            End If
        End If
    Next record
2651     For Each record In records
2652         If record("kind") = "line" Then
2653             a = record("a")
2654             b = record("b")
2655             runX = b(0) - a(0)
2656             runY = b(1) - a(1)
2657             size = Sqr(runX * runX + runY * runY)
2658             If size > 0.000000001 Then
2659                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2660                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2661                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2662                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2663                         Set PlanReference = record
2664                         Exit Function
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
2676     dx = second(0) - first(0)
2677     dy = second(1) - first(1)
2678     length = Sqr(dx * dx + dy * dy)
2679     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2680     Set lineRecord = PlanSingle(records, first, second)
2681     If Not lineRecord Is Nothing Then
2682         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2684         DimensionPlan.Add lineRecord
2685         Exit Function
    End If
2687     Set one = PlanReference(records, first, dx / length, dy / length)
2688     Set two = PlanReference(records, second, dx / length, dy / length)
2689     If one Is Nothing Or two Is Nothing Then Exit Function
2690     If one Is two Then Exit Function
2691     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2693     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2695     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2699     On Error GoTo Failed
2700     Pick entity, appendSelection, 0
2701     TryPick = True
2702     Exit Function
Failed:
2704     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2711     doc.ClearSelection2 True
2712     If source Is Nothing Then
2713         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2715         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2718         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2720         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2722         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2724     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2726     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2728     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2729         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2731         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2733         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2735         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2736         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2738     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2744     For Each record In plan
2745         If Len(kinds) > 0 Then kinds = kinds & "+"
2746         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2749     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2751     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2753     doc.ClearSelection2 True
2754     Set pickView = view
2755     i = 0
2756     For Each record In plan
2757         If Not TryPick(record("entity"), i > 0) Then
2758             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2760             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2761             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2763         i = i + 1
    Next record
2765     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2767     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
2769     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
2771     Set display = doc.AddDimension2(textX, textY, 0#)
2772     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
2774     Set dimensionValue = display.GetDimension2(0)
2775     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
2777     measured = dimensionValue.SystemValue / 0.001
2778     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2780     doc.ClearSelection2 True
2781     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2787     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
2789     Set view = drawingInterface.GetFirstView()
2790     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
2792         Set display = view.GetFirstDisplayDimension5()
2793         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
2795             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2796             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
2798             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
2800             If seen.Exists(key) Then
2801                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
2804                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
2807             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
2810         Set view = view.GetNextView()
    Loop
2812     For i = LBound(expected) To UBound(expected)
2813         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
2815         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2816         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
2818             seen.Remove key
        Else
2820             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
2824     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2825     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
2836     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
2838     Set sheetObject = drawingInterface.GetCurrentSheet()
2839     Require sheetObject, "The new drawing has no current sheet"
2840     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
2842     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
2843     labels = Array("base", "vertical", "beside")
2844     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
2845     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
2846     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
2847     For k = 0 To 2
2848         Set activeView = views(k)
2849         axes(k) = ViewDrop(activeView)
2850         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
2852         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
2854     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
2855     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
2856     ReDim expected(UBound(dims))
2857     For index = 0 To UBound(dims)
2858         dimensionItem = dims(index)
2859         expected(index) = CDbl(dimensionItem(0))
2860         chosenView = -1
2861         For k = 0 To 2
2862             If Not cacheDone(k) Then
2863                 Set activeView = views(k)
2864                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
2865                 cacheDone(k) = True
            End If
2867             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
2868             If Not plan Is Nothing Then
2869                 chosenView = k
2870                 Exit For
            End If
        Next k
2873         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
2874         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
2876         outline = activeView.GetOutline()
2877         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
2878         text = ""
    stepLabel = currentIdentity & ": Count"
2880         For k = 0 To plan.Count - 1
2881             If k > 0 Then text = text & " + "
2882             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
2885         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
2887     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2894     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2896     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2897     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2899     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2900     If Err.Number = 0 Then SaveFile path
2901     failureNumber = Err.Number
2902     failure = Err.Description
2903     failingStep = stepLabel
2904     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2906     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2907     stepLabel = failingStep
2908     On Error GoTo 0
2909     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2910     stepLabel = currentIdentity & ": DXF file check"
2911     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
2913     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
2915     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
2917     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
2922     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
2923     Set BreakCornerFeature = NewestFeature()
2924     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2926     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
2932     Set FoldedFlatPattern = FindFeature("FlatPattern")
2933     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
2935     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
2936     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
2937     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
2949     along = distance: across = distance * Tan(angle)
2950     If wantFlipped Then
2951         wanted = across: other = along
    Else
2953         wanted = along: other = across
    End If
2955     flipBit = wantFlipped
2956     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2958         doc.ClearSelection2 True
2959         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
2960         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2962         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
2963         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
2964         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
2966         closeFlag = face.GetClosestPointOn(ex, ey, ez)
2967         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
2968         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
2969         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
2970         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2972         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2974         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2976         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
2977         flipBit = Not flipBit
    Next attempt
2979     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
2980     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
2987     RecordMitigation "fillet3-variable-doc-example", True, True
2988     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2990     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
2992         doc.ClearSelection2 True
2993         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
2996     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
2997     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3008     RecordMitigation "fillet-variable-featuredata", True, True
3009     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3010     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3011     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3013     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3015     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3016     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3018     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3019     Set edgeArray(0) = edge
3020     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3022     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3024     count = filletData.FilletItemsCount
3025     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3027         RecordMitigation "fillet-variable-access-selections", True, True
3028         firstCount = count
3029         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3030         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3032         accessed = filletData.AccessSelections(doc, Nothing)
3033         failureNumber = Err.Number
3034         failure = Err.Description
3035         Err.Clear
3036         On Error GoTo 0
3037         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3041             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3042             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3044         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3046         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3048         count = filletData.FilletItemsCount
3049         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3051             If accessed Then filletData.ReleaseSelectionAccess
3052             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3054         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3057     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3059     Set ends(1) = edge.GetEndVertex()
3060     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3062         Set filletItem = filletData.GetFilletItemAtIndex(index)
3063         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3064         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3066         point = filletItem.GetPoint()
3067         failure = Err.Description
3068         If Err.Number <> 0 Then point = Empty
3069         Err.Clear
3070         On Error GoTo 0
3071         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3072         matched = -1
3073         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3075             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3077         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3078         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3079         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3081         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3084     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3086     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3087     If VariableFilletFeatureData Is Nothing Then
3088         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3090         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
3095     If value Then
3096         YesNo = "True"
    Else
3098         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3107     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3109     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3111     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3112     If selected Or after = before + 1 Then
3113         If Not selected Then
3114             RecordMitigation "feature-select2-false-but-selected", True, True
3115             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3117         Exit Sub
    End If
3119     If Len(byNameType) > 0 Then
3120         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3122         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3124         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3125             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3126             Exit Sub
        End If
    End If
3129     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Sub SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3135     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3136     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3138         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3140         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3142         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3143         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3144         If grew = 1 Then
3145             If i > 0 Then
3146                 RecordMitigation "start-point-select-type", True, True
3147                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3149             Exit Sub
        End If
    Next i
3152     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Sub

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3158     If candidate Is Nothing Then
3159         Set made = NewestFeature()
    Else
3161         Set made = candidate
    End If
3163     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3165     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3167     shown = made.Name
3168     For Each piece In Split(LCase$(wanted), "|")
3169         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3171     If shown = beforeName Or Not found Then
3172         stepLabel = currentIdentity & ": " & apiName
3173         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3175     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3180     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3182     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3186     If returned Then Exit Sub
3187     RecordMitigation "variable-helix-call-returned-false", False, True
3188     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3196     Set helixData = helix.GetDefinition()
3197     If helixData Is Nothing Then
3198         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3199         Exit Sub
    End If
3201     pitchCount = "n/a"
3202     If wantVariable Then
3203         pitchCount = "unreadable"
3204         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3206         pitchCount = CStr(helixData.PitchCount)
3207         If Err.Number <> 0 Then pitchCount = "unreadable"
3208         Err.Clear
3209         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3212     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3214     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3219     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3220     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3222         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3224     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3226         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3228     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3230         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3232     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3233     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3240     doc.ClearSelection2 True
3241     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3242     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3244     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3245     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3246     HelixReadBack made, expected, label, False
3247     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Defined by pitch and revolution; every later
    ' region's Height argument carries its cumulative revolutions.
    Dim beforeName As String, candidate As Object, made As Object, i As Long
    stepLabel = currentIdentity & ": ClearSelection2"
3255     doc.ClearSelection2 True
3256     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3257     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3259     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, swHelixDefinedBy_PitchAndRevolution, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3261     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3262     For i = 1 To (UBound(regions) + 1) \ 3 - 1
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3264         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(regions(3 * i), regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3267     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3268     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3269     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3270     Set BuildVariableHelix = made
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve (mark 0) and coincident with its start point (mark 1).
    Dim beforeName As String, made As Object, summary As String
    stepLabel = currentIdentity & ": ClearSelection2"
3277     doc.ClearSelection2 True
3278     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3279     SelectStartPoint x, y, z
3280     summary = SelectionSummary()
3281     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3283     Set made = doc.FeatureManager.InsertRefPlane(swRefPlaneReferenceConstraint_Perpendicular, 0#, swRefPlaneReferenceConstraint_Coincident, 0#, 0, 0#)
3284     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3285     Set PlaneNormalToCurve = made
End Function

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3291     doc.ClearSelection2 True
3292     sketchPlane = "on_plane"
3293     Require planeFeature, "Profile plane was not built"
3294     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3296     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3298     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3303     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3304     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3305     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3312     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3314     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3316     Set centrePoint = circleSegment.GetCenterPoint2()
3317     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3319     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3321     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3323     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3325     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3327     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3328     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3330     doc.SketchAddConstraints "sgATPIERCE"
3331     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3332     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3334     doc.ClearSelection2 True
3335     Exit Sub
Skipped:
3337     reason = Err.Description
3338     On Error Resume Next
3339     RecordMitigation "pierce-relation-skipped", True, True
3340     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3341     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3343     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3347     Select Case index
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
3459     Select Case index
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
3571     Select Case index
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
3583     Select Case index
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
3695     checkFailures = ""
3696     checkReport = ""
3697     Select Case index
        Case 0
3699             ExpectVolume 6000.0#
3700             ExpectBound 0, -1, -10.0#
3701             ExpectBound 1, -1, -15.0#
3702             ExpectBound 2, -1, 0.0#
3703             ExpectBound 0, 1, 10.0#
3704             ExpectBound 1, 1, 15.0#
3705             ExpectBound 2, 1, 10.0#
        Case 1
3707             ExpectVolume 7200.0#
3708             ExpectBound 0, -1, -10.0#
3709             ExpectBound 1, -1, -15.0#
3710             ExpectBound 2, -1, 0.0#
3711             ExpectBound 0, 1, 10.0#
3712             ExpectBound 1, 1, 15.0#
3713             ExpectBound 2, 1, 12.0#
        Case 2
3715             ExpectVolume 62831.85#
3716             ExpectBound 0, -1, -30.0#
3717             ExpectBound 1, -1, -30.0#
3718             ExpectBound 2, -1, 0.0#
3719             ExpectBound 0, 1, 30.0#
3720             ExpectBound 1, 1, 30.0#
3721             ExpectBound 2, 1, 40.0#
        Case 3
3723             ExpectVolume 47123.89#
3724             ExpectBound 2, -1, 0.0#
3725             ExpectBound 2, 1, 40.0#
        Case 4
3727             ExpectVolume 5803.65#
3728             ExpectBound 0, -1, -10.0#
3729             ExpectBound 1, -1, -15.0#
3730             ExpectBound 2, -1, 0.0#
3731             ExpectBound 0, 1, 10.0#
3732             ExpectBound 1, 1, 15.0#
3733             ExpectBound 2, 1, 10.0#
        Case 5
3735             ExpectVolume 5671.7#
3736             ExpectBound 0, -1, -10.0#
3737             ExpectBound 1, -1, -15.0#
3738             ExpectBound 2, -1, 0.0#
3739             ExpectBound 0, 1, 10.0#
3740             ExpectBound 1, 1, 15.0#
3741             ExpectBound 2, 1, 10.0#
        Case 6
3743             ExpectVolume 5991.42#
3744             ExpectBound 0, -1, -10.0#
3745             ExpectBound 1, -1, -15.0#
3746             ExpectBound 2, -1, 0.0#
3747             ExpectBound 0, 1, 10.0#
3748             ExpectBound 1, 1, 15.0#
3749             ExpectBound 2, 1, 10.0#
        Case 7
3751             ExpectVolume 5980.69#
3752             ExpectBound 0, -1, -10.0#
3753             ExpectBound 1, -1, -15.0#
3754             ExpectBound 2, -1, 0.0#
3755             ExpectBound 0, 1, 10.0#
3756             ExpectBound 1, 1, 15.0#
3757             ExpectBound 2, 1, 10.0#
        Case 8
3759             ExpectVolume 5982.83#
3760             ExpectBound 0, -1, -10.0#
3761             ExpectBound 1, -1, -15.0#
3762             ExpectBound 2, -1, 0.0#
3763             ExpectBound 0, 1, 10.0#
3764             ExpectBound 1, 1, 15.0#
3765             ExpectBound 2, 1, 10.0#
        Case 9
3767             ExpectBound 0, -1, -10.0#
3768             ExpectBound 1, -1, -15.0#
3769             ExpectBound 2, -1, 0.0#
3770             ExpectBound 0, 1, 10.0#
3771             ExpectBound 1, 1, 15.0#
3772             ExpectBound 2, 1, 10.0#
        Case 10
3774             ExpectBound 0, -1, -10.0#
3775             ExpectBound 1, -1, -15.0#
3776             ExpectBound 2, -1, 0.0#
3777             ExpectBound 0, 1, 10.0#
3778             ExpectBound 1, 1, 15.0#
3779             ExpectBound 2, 1, 10.0#
        Case 11
3781             ExpectVolume 5990.0#
3782             ExpectBound 0, -1, -10.0#
3783             ExpectBound 1, -1, -15.0#
3784             ExpectBound 2, -1, 0.0#
3785             ExpectBound 0, 1, 10.0#
3786             ExpectBound 1, 1, 15.0#
3787             ExpectBound 2, 1, 10.0#
        Case 12
3789             ExpectVolume 5977.5#
3790             ExpectBound 0, -1, -10.0#
3791             ExpectBound 1, -1, -15.0#
3792             ExpectBound 2, -1, 0.0#
3793             ExpectBound 0, 1, 10.0#
3794             ExpectBound 1, 1, 15.0#
3795             ExpectBound 2, 1, 10.0#
        Case 13
3797             ExpectVolume 5980.0#
3798             ExpectBound 0, -1, -10.0#
3799             ExpectBound 1, -1, -15.0#
3800             ExpectBound 2, -1, 0.0#
3801             ExpectBound 0, 1, 10.0#
3802             ExpectBound 1, 1, 15.0#
3803             ExpectBound 2, 1, 10.0#
        Case 14
3805             ExpectVolume 5980.0#
3806             ExpectBound 0, -1, -10.0#
3807             ExpectBound 1, -1, -15.0#
3808             ExpectBound 2, -1, 0.0#
3809             ExpectBound 0, 1, 10.0#
3810             ExpectBound 1, 1, 15.0#
3811             ExpectBound 2, 1, 10.0#
        Case 15
3813             ExpectVolume 5976.91#
3814             ExpectBound 0, -1, -10.0#
3815             ExpectBound 1, -1, -15.0#
3816             ExpectBound 2, -1, 0.0#
3817             ExpectBound 0, 1, 10.0#
3818             ExpectBound 1, 1, 15.0#
3819             ExpectBound 2, 1, 10.0#
        Case 16
3821             ExpectVolume 5976.91#
3822             ExpectBound 0, -1, -10.0#
3823             ExpectBound 1, -1, -15.0#
3824             ExpectBound 2, -1, 0.0#
3825             ExpectBound 0, 1, 10.0#
3826             ExpectBound 1, 1, 15.0#
3827             ExpectBound 2, 1, 10.0#
        Case 17
3829             ExpectVolume 2098.5#
3830             ExpectBound 0, -1, -10.0#
3831             ExpectBound 1, -1, -15.0#
3832             ExpectBound 2, -1, 0.0#
3833             ExpectBound 0, 1, 10.0#
3834             ExpectBound 1, 1, 15.0#
3835             ExpectBound 2, 1, 10.0#
        Case 18
3837             ExpectVolume 2672.0#
3838             ExpectBound 0, -1, -10.0#
3839             ExpectBound 1, -1, -15.0#
3840             ExpectBound 2, -1, 0.0#
3841             ExpectBound 0, 1, 10.0#
3842             ExpectBound 1, 1, 15.0#
3843             ExpectBound 2, 1, 10.0#
        Case 19
3845             ExpectVolume 11623.01#
3846             ExpectBound 0, -1, 0.0#
3847             ExpectBound 1, -1, 0.0#
3848             ExpectBound 2, -1, 0.0#
3849             ExpectBound 0, 1, 60.0#
3850             ExpectBound 1, 1, 40.0#
3851             ExpectBound 2, 1, 5.0#
        Case 20
3853             ExpectVolume 11497.35#
3854             ExpectBound 0, -1, 0.0#
3855             ExpectBound 1, -1, 0.0#
3856             ExpectBound 2, -1, 0.0#
3857             ExpectBound 0, 1, 60.0#
3858             ExpectBound 1, 1, 40.0#
3859             ExpectBound 2, 1, 5.0#
        Case 21
3861             ExpectVolume 13288.94#
3862             ExpectBound 0, -1, -30.0#
3863             ExpectBound 1, -1, -30.0#
3864             ExpectBound 2, -1, 0.0#
3865             ExpectBound 0, 1, 30.0#
3866             ExpectBound 1, 1, 30.0#
3867             ExpectBound 2, 1, 5.0#
        Case 22
3869             ExpectVolume 13006.19#
3870             ExpectBound 0, -1, -30.0#
3871             ExpectBound 1, -1, -30.0#
3872             ExpectBound 2, -1, 0.0#
3873             ExpectBound 0, 1, 30.0#
3874             ExpectBound 1, 1, 30.0#
3875             ExpectBound 2, 1, 5.0#
        Case 23
3877             ExpectVolume 6250.0#
3878             ExpectBound 0, -1, -10.0#
3879             ExpectBound 1, -1, -20.0#
3880             ExpectBound 2, -1, 0.0#
3881             ExpectBound 0, 1, 10.0#
3882             ExpectBound 1, 1, 20.0#
3883             ExpectBound 2, 1, 10.0#
        Case 24
3885             ExpectVolume 6300.0#
3886             ExpectBound 0, -1, -10.0#
3887             ExpectBound 1, -1, -20.0#
3888             ExpectBound 2, -1, 0.0#
3889             ExpectBound 0, 1, 10.0#
3890             ExpectBound 1, 1, 20.0#
3891             ExpectBound 2, 1, 10.0#
        Case 25
3893             ExpectVolume 825.71#
        Case 26
3895             ExpectVolume 1290.17#
        Case 27
3897             ExpectBound 0, -1, -10.0#
3898             ExpectBound 1, -1, -10.0#
3899             ExpectBound 2, -1, 0.0#
3900             ExpectBound 0, 1, 10.0#
3901             ExpectBound 1, 1, 10.0#
3902             ExpectBound 2, 1, 30.0#
        Case 28
3904             ExpectBound 0, -1, -10.0#
3905             ExpectBound 1, -1, -10.0#
3906             ExpectBound 2, -1, 0.0#
3907             ExpectBound 0, 1, 10.0#
3908             ExpectBound 1, 1, 10.0#
3909             ExpectBound 2, 1, 40.0#
        Case 29
3911             ExpectVolume 6000.0#
3912             ExpectSize 0, 20.0#
3913             ExpectSize 1, 30.0#
3914             ExpectSize 2, 10.0#
        Case 30
3916             ExpectVolume 9375.0#
3917             ExpectSize 0, 25.0#
3918             ExpectSize 1, 30.0#
3919             ExpectSize 2, 12.5#
        Case 31
3921             ExpectVolume 392.7#
3922             ExpectBound 0, -1, -5.0#
3923             ExpectBound 1, -1, -5.0#
3924             ExpectBound 2, -1, 15.0#
3925             ExpectBound 0, 1, 5.0#
3926             ExpectBound 1, 1, 5.0#
3927             ExpectBound 2, 1, 20.0#
        Case 32
3929             ExpectVolume 392.7#
3930             ExpectBound 0, -1, -5.0#
3931             ExpectBound 1, -1, -5.0#
3932             ExpectBound 2, -1, 20.0#
3933             ExpectBound 0, 1, 5.0#
3934             ExpectBound 1, 1, 5.0#
3935             ExpectBound 2, 1, 25.0#
        Case 33
3937             ExpectVolume 299.43#
        Case 34
3939             ExpectVolume 318.09#
        Case 35
3941             ExpectVolume 6000.0#
3942             ExpectBound 0, -1, -10.0#
3943             ExpectBound 1, -1, -15.0#
3944             ExpectBound 2, -1, 0.0#
3945             ExpectBound 0, 1, 10.0#
3946             ExpectBound 1, 1, 15.0#
3947             ExpectBound 2, 1, 10.0#
        Case 36
3949             ExpectVolume 6000.0#
3950             ExpectBound 0, -1, -10.0#
3951             ExpectBound 1, -1, -15.0#
3952             ExpectBound 2, -1, 0.0#
3953             ExpectBound 0, 1, 10.0#
3954             ExpectBound 1, 1, 15.0#
3955             ExpectBound 2, 1, 10.0#
        Case 37
3957             ExpectVolume 392.7#
3958             ExpectSize 0, 5.0#
3959             ExpectSize 1, 5.0#
3960             ExpectSize 2, 20.0#
        Case 38
3962             ExpectVolume 12000.0#
3963             ExpectBound 0, -1, 0.0#
3964             ExpectBound 1, -1, 0.0#
3965             ExpectBound 2, -1, 0.0#
3966             ExpectBound 0, 1, 100.0#
3967             ExpectBound 1, 1, 60.0#
3968             ExpectBound 2, 1, 2.0#
3969             ExpectSheet "bend_radius", 1.0#
3970             ExpectSheet "k_factor", 0.44#
3971             ExpectSheet "thickness", 2.0#
        Case 39
3973             ExpectVolume 15000.0#
3974             ExpectBound 0, -1, 0.0#
3975             ExpectBound 1, -1, 0.0#
3976             ExpectBound 2, -1, 0.0#
3977             ExpectBound 0, 1, 100.0#
3978             ExpectBound 1, 1, 60.0#
3979             ExpectBound 2, 1, 2.5#
3980             ExpectSheet "bend_radius", 1.0#
3981             ExpectSheet "k_factor", 0.44#
3982             ExpectSheet "thickness", 2.5#
        Case 40
3984             ExpectVolume 15428.32#
3985             ExpectBound 0, -1, 0.0#
3986             ExpectBound 1, -1, 0.0#
3987             ExpectBound 2, -1, 0.0#
3988             ExpectBound 0, 1, 100.0#
3989             ExpectBound 2, 1, 20.0#
3990             ExpectSheet "bend_radius", 1.0#
3991             ExpectSheet "k_factor", 0.44#
3992             ExpectSheet "thickness", 2.0#
        Case 41
3994             ExpectVolume 16428.32#
3995             ExpectBound 0, -1, 0.0#
3996             ExpectBound 1, -1, 0.0#
3997             ExpectBound 2, -1, 0.0#
3998             ExpectBound 0, 1, 100.0#
3999             ExpectBound 2, 1, 25.0#
4000             ExpectSheet "bend_radius", 1.0#
4001             ExpectSheet "k_factor", 0.44#
4002             ExpectSheet "thickness", 2.0#
        Case 42
4004             ExpectSheet "bend_radius", 1.0#
4005             ExpectSheet "k_factor", 0.44#
4006             ExpectSheet "thickness", 2.0#
        Case 43
4008             ExpectSheet "bend_radius", 1.0#
4009             ExpectSheet "k_factor", 0.44#
4010             ExpectSheet "thickness", 2.0#
        Case 44
4012             ExpectSheet "bend_radius", 1.0#
4013             ExpectSheet "k_factor", 0.44#
4014             ExpectSheet "thickness", 2.0#
        Case 45
4016             ExpectBound 0, -1, 0.0#
4017             ExpectBound 1, -1, 0.0#
4018             ExpectBound 2, -1, 0.0#
4019             ExpectBound 0, 1, 100.0#
4020             ExpectBound 2, 1, 20.0#
4021             ExpectSheet "bend_radius", 1.0#
4022             ExpectSheet "k_factor", 0.44#
4023             ExpectSheet "thickness", 2.0#
        Case 46
4025             ExpectBound 0, -1, 0.0#
4026             ExpectBound 1, -1, 0.0#
4027             ExpectBound 2, -1, 0.0#
4028             ExpectBound 0, 1, 100.0#
4029             ExpectBound 2, 1, 20.0#
4030             ExpectSheet "bend_radius", 1.0#
4031             ExpectSheet "k_factor", 0.44#
4032             ExpectSheet "thickness", 2.0#
        Case 47
4034             ExpectVolume 15428.32#
4035             ExpectBound 0, -1, 0.0#
4036             ExpectBound 1, -1, 0.0#
4037             ExpectBound 2, -1, 0.0#
4038             ExpectBound 0, 1, 100.0#
4039             ExpectBound 2, 1, 20.0#
4040             ExpectSheet "bend_radius", 1.0#
4041             ExpectSheet "k_factor", 0.44#
4042             ExpectSheet "thickness", 2.0#
        Case 49
4044             ExpectBound 0, -1, 0.0#
4045             ExpectBound 1, -1, 0.0#
4046             ExpectBound 2, -1, 0.0#
4047             ExpectBound 2, 1, 20.0#
4048             ExpectSheet "bend_radius", 1.0#
4049             ExpectSheet "k_factor", 0.44#
4050             ExpectSheet "thickness", 2.0#
        Case 50
4052             ExpectBound 0, -1, 0.0#
4053             ExpectBound 1, -1, 0.0#
4054             ExpectBound 2, -1, 0.0#
4055             ExpectBound 2, 1, 20.0#
4056             ExpectSheet "bend_radius", 1.0#
4057             ExpectSheet "k_factor", 0.44#
4058             ExpectSheet "thickness", 2.0#
        Case 51
4060             ExpectBound 0, -1, 0.0#
4061             ExpectBound 1, -1, 0.0#
4062             ExpectBound 2, -1, 0.0#
4063             ExpectBound 2, 1, 20.0#
4064             ExpectSheet "bend_radius", 1.0#
4065             ExpectSheet "k_factor", 0.44#
4066             ExpectSheet "thickness", 2.0#
        Case 52
4068             ExpectBound 0, -1, 0.0#
4069             ExpectBound 1, -1, 0.0#
4070             ExpectBound 2, -1, 0.0#
4071             ExpectBound 2, 1, 20.0#
4072             ExpectSheet "bend_radius", 1.0#
4073             ExpectSheet "k_factor", 0.44#
4074             ExpectSheet "thickness", 2.0#
        Case 53
4076             ExpectBound 0, -1, 0.0#
4077             ExpectBound 1, -1, 0.0#
4078             ExpectBound 2, -1, 0.0#
4079             ExpectBound 2, 1, 20.0#
4080             ExpectSheet "bend_radius", 1.0#
4081             ExpectSheet "k_factor", 0.44#
4082             ExpectSheet "thickness", 2.0#
        Case 54
4084             ExpectBound 0, -1, 0.0#
4085             ExpectBound 1, -1, 0.0#
4086             ExpectBound 2, -1, 0.0#
4087             ExpectBound 2, 1, 20.0#
4088             ExpectSheet "bend_radius", 1.0#
4089             ExpectSheet "k_factor", 0.44#
4090             ExpectSheet "thickness", 2.0#
        Case 55
4092             ExpectVolume 16970.8#
4093             ExpectSheet "bend_radius", 1.0#
4094             ExpectSheet "k_factor", 0.44#
4095             ExpectSheet "thickness", 2.0#
        Case 56
4097             ExpectVolume 17027.88#
4098             ExpectSheet "bend_radius", 1.0#
4099             ExpectSheet "k_factor", 0.44#
4100             ExpectSheet "thickness", 2.0#
        Case 60
4102             ExpectVolume 16970.8#
4103             ExpectSheet "bend_radius", 1.0#
4104             ExpectSheet "k_factor", 0.44#
4105             ExpectSheet "thickness", 2.0#
        Case 61
4107             ExpectSheet "bend_radius", 1.0#
4108             ExpectSheet "k_factor", 0.44#
4109             ExpectSheet "thickness", 2.0#
        Case 62
4111             ExpectBound 0, -1, 0.0#
4112             ExpectBound 1, -1, 0.0#
4113             ExpectBound 2, -1, 0.0#
4114             ExpectBound 2, 1, 20.0#
4115             ExpectSheet "bend_radius", 1.0#
4116             ExpectSheet "k_factor", 0.44#
4117             ExpectSheet "thickness", 2.0#
        Case 63
4119             ExpectVolume 15428.32#
4120             ExpectSheet "bend_radius", 1.0#
4121             ExpectSheet "k_factor", 0.44#
4122             ExpectSheet "thickness", 2.0#
        Case 64
4124             ExpectVolume 15428.32#
4125             ExpectSheet "bend_radius", 1.0#
4126             ExpectSheet "k_factor", 0.44#
4127             ExpectSheet "thickness", 2.0#
        Case 65
4129             ExpectVolume 15428.32#
4130             ExpectSheet "bend_radius", 1.0#
4131             ExpectSheet "k_factor", 0.44#
4132             ExpectSheet "thickness", 2.0#
        Case 66
4134             ExpectVolume 15428.32#
4135             ExpectSheet "bend_radius", 1.0#
4136             ExpectSheet "k_factor", 0.44#
4137             ExpectSheet "thickness", 2.0#
        Case 67
4139             ExpectVolume 11996.14#
4140             ExpectBound 0, -1, 0.0#
4141             ExpectBound 1, -1, 0.0#
4142             ExpectBound 2, -1, 0.0#
4143             ExpectBound 0, 1, 100.0#
4144             ExpectBound 1, 1, 60.0#
4145             ExpectBound 2, 1, 2.0#
4146             ExpectSheet "bend_radius", 1.0#
4147             ExpectSheet "k_factor", 0.44#
4148             ExpectSheet "thickness", 2.0#
        Case 68
4150             ExpectVolume 11989.27#
4151             ExpectBound 0, -1, 0.0#
4152             ExpectBound 1, -1, 0.0#
4153             ExpectBound 2, -1, 0.0#
4154             ExpectBound 0, 1, 100.0#
4155             ExpectBound 1, 1, 60.0#
4156             ExpectBound 2, 1, 2.0#
4157             ExpectSheet "bend_radius", 1.0#
4158             ExpectSheet "k_factor", 0.44#
4159             ExpectSheet "thickness", 2.0#
        Case 69
4161             ExpectVolume 11984.55#
4162             ExpectBound 0, -1, 0.0#
4163             ExpectBound 1, -1, 0.0#
4164             ExpectBound 2, -1, 0.0#
4165             ExpectBound 0, 1, 100.0#
4166             ExpectBound 1, 1, 60.0#
4167             ExpectBound 2, 1, 2.0#
4168             ExpectSheet "bend_radius", 1.0#
4169             ExpectSheet "k_factor", 0.44#
4170             ExpectSheet "thickness", 2.0#
        Case 70
4172             ExpectVolume 11943.45#
4173             ExpectBound 0, -1, 0.0#
4174             ExpectBound 1, -1, 0.0#
4175             ExpectBound 2, -1, 0.0#
4176             ExpectBound 0, 1, 100.0#
4177             ExpectBound 1, 1, 60.0#
4178             ExpectBound 2, 1, 2.0#
4179             ExpectSheet "bend_radius", 1.0#
4180             ExpectSheet "k_factor", 0.44#
4181             ExpectSheet "thickness", 2.0#
        Case 71
4183             ExpectVolume 11830.35#
4184             ExpectBound 0, -1, 0.0#
4185             ExpectBound 1, -1, 0.0#
4186             ExpectBound 2, -1, 0.0#
4187             ExpectBound 0, 1, 100.0#
4188             ExpectBound 1, 1, 60.0#
4189             ExpectBound 2, 1, 2.0#
4190             ExpectSheet "bend_radius", 1.0#
4191             ExpectSheet "k_factor", 0.44#
4192             ExpectSheet "thickness", 2.0#
        Case 72
4194             ExpectVolume 11660.71#
4195             ExpectBound 0, -1, 0.0#
4196             ExpectBound 1, -1, 0.0#
4197             ExpectBound 2, -1, 0.0#
4198             ExpectBound 0, 1, 100.0#
4199             ExpectBound 1, 1, 60.0#
4200             ExpectBound 2, 1, 2.0#
4201             ExpectSheet "bend_radius", 1.0#
4202             ExpectSheet "k_factor", 0.44#
4203             ExpectSheet "thickness", 2.0#
        Case 73
4205             ExpectVolume 11660.71#
4206             ExpectBound 0, -1, 0.0#
4207             ExpectBound 1, -1, 0.0#
4208             ExpectBound 2, -1, 0.0#
4209             ExpectBound 0, 1, 100.0#
4210             ExpectBound 1, 1, 60.0#
4211             ExpectBound 2, 1, 2.0#
4212             ExpectSheet "bend_radius", 1.0#
4213             ExpectSheet "k_factor", 0.44#
4214             ExpectSheet "thickness", 2.0#
        Case 97
4216             ExpectVolume 792.06#
4217             ExpectBound 0, -1, -11.0#
4218             ExpectBound 1, -1, -0.997#
4219             ExpectBound 2, -1, -11.0#
4220             ExpectBound 0, 1, 11.0#
4221             ExpectBound 1, 1, 20.997#
4222             ExpectBound 2, 1, 11.0#
        Case 98
4224             ExpectVolume 792.06#
4225             ExpectBound 0, -1, -11.0#
4226             ExpectBound 1, -1, -20.997#
4227             ExpectBound 2, -1, -11.0#
4228             ExpectBound 0, 1, 11.0#
4229             ExpectBound 1, 1, 0.997#
4230             ExpectBound 2, 1, 11.0#
        Case 99
4232             ExpectVolume 792.06#
4233             ExpectBound 0, -1, -11.0#
4234             ExpectBound 1, -1, -0.997#
4235             ExpectBound 2, -1, -11.0#
4236             ExpectBound 0, 1, 11.0#
4237             ExpectBound 1, 1, 20.997#
4238             ExpectBound 2, 1, 11.0#
        Case 100
4240             ExpectVolume 792.06#
4241             ExpectBound 0, -1, -11.0#
4242             ExpectBound 1, -1, -0.997#
4243             ExpectBound 2, -1, -11.0#
4244             ExpectBound 0, 1, 11.0#
4245             ExpectBound 1, 1, 20.997#
4246             ExpectBound 2, 1, 11.0#
        Case 101
4248             ExpectVolume 792.06#
4249             ExpectBound 0, -1, -11.0#
4250             ExpectBound 1, -1, -0.997#
4251             ExpectBound 2, -1, -11.0#
4252             ExpectBound 0, 1, 11.0#
4253             ExpectBound 1, 1, 20.997#
4254             ExpectBound 2, 1, 11.0#
        Case 102
4256             ExpectVolume 1580.51#
4257             ExpectBound 1, -1, -1.0#
4258             ExpectBound 1, 1, 1.0#
4259             ExpectSize 0, 59.512#
4260             ExpectSize 1, 2.0#
4261             ExpectSize 2, 57.023#
        Case 103
4263             ExpectBound 1, -1, -0.997#
4264             ExpectBound 1, 1, 20.998#
4265             ExpectSize 0, 28.612#
4266             ExpectSize 1, 21.995#
4267             ExpectSize 2, 28.173#
        Case 104
4269             ExpectBound 0, -1, -11.0#
4270             ExpectBound 1, -1, -0.997#
4271             ExpectBound 2, -1, -11.0#
4272             ExpectBound 0, 1, 11.0#
4273             ExpectBound 2, 1, 11.0#
        Case 105
4275             ExpectVolume 9608.63#
4276             ExpectBound 0, -1, 0.0#
4277             ExpectBound 1, -1, 0.0#
4278             ExpectBound 2, -1, 0.0#
4279             ExpectBound 0, 1, 40.0#
4280             ExpectBound 1, 1, 30.0#
4281             ExpectBound 2, 1, 30.0#
    End Select
4283     FinishChecks
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
4287     Select Case index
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
4399     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4403     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4409     Select Case index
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
4485             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4486             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4488             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4489             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4491             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4492             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4494             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4495             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4497             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4498             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4500             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4501             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4503             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4504             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4506             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4507             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4509             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4510             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4512             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4513             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4515             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4516             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4518             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4519             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4521             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4522             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4524             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4525             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4527             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4528             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4530             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4531             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4533             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4534             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4536             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4537             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4539             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4540             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4542             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4543             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4545             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4546             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4548             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4549             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4551             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4552             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
4563             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
4568     Select Case index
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
4601     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4602     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4604     doc.ClearSelection2 True
4605     StartSketch "XY", Nothing, 0.0#
4606     p = LocalPoint(0.0#, 0.0#, 0.0#)
4607     q = p
4608     p(0) = p(0) - 0.01#
4609     p(1) = p(1) - 0.015#
4610     q(0) = q(0) + 0.01#
4611     q(1) = q(1) + 0.015#
4612     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4613     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4615     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4616     EndEntity
4617     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4618     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4619     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4621     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4623     doc.SketchManager.InsertSketch True
4624     Set feature = NewestFeature()
4625     Remember "0", feature
4626     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4629     doc.ClearSelection2 True
4630     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4632     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4634     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4635     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4643     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4646     doc.ClearSelection2 True
4647     StartSketch "XY", Nothing, 0.0#
4648     p = LocalPoint(0.0#, 0.0#, 0.0#)
4649     q = p
4650     p(0) = p(0) - 0.01#
4651     p(1) = p(1) - 0.015#
4652     q(0) = q(0) + 0.01#
4653     q(1) = q(1) + 0.015#
4654     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4655     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4657     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4658     EndEntity
4659     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4660     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4661     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4663     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4665     doc.SketchManager.InsertSketch True
4666     Set feature = NewestFeature()
4667     Remember "0", feature
4668     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4671     doc.ClearSelection2 True
4672     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4674     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4676     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4677     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4686     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4689     doc.ClearSelection2 True
4690     StartSketch "XZ", Nothing, 0.0#
4691     p = LocalPoint(0.02#, 0.0#, 0.0#)
4692     q = LocalPoint(0.03#, 0.0#, 0.04#)
4693     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4694     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4696     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4697     EndEntity
4698     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4699     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4700     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4702     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4704     doc.SketchManager.InsertSketch True
4705     Set feature = NewestFeature()
4706     Remember "0", feature
4707     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4710     doc.ClearSelection2 True
4711     Set feature = Ref("last")
4712     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4714     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4716     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4718     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4720     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4721     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4730     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4733     doc.ClearSelection2 True
4734     StartSketch "XZ", Nothing, 0.0#
4735     p = LocalPoint(0.02#, 0.0#, 0.0#)
4736     q = LocalPoint(0.03#, 0.0#, 0.04#)
4737     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4738     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4740     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4741     EndEntity
4742     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4743     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4744     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4746     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4748     doc.SketchManager.InsertSketch True
4749     Set feature = NewestFeature()
4750     Remember "0", feature
4751     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4754     doc.ClearSelection2 True
4755     Set feature = Ref("last")
4756     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4758     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4760     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4762     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4764     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4765     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4774     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4775     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4777     doc.ClearSelection2 True
4778     StartSketch "XY", Nothing, 0.0#
4779     p = LocalPoint(0.0#, 0.0#, 0.0#)
4780     q = p
4781     p(0) = p(0) - 0.01#
4782     p(1) = p(1) - 0.015#
4783     q(0) = q(0) + 0.01#
4784     q(1) = q(1) + 0.015#
4785     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4786     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4788     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4789     EndEntity
4790     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4791     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4792     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4794     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4796     doc.SketchManager.InsertSketch True
4797     Set feature = NewestFeature()
4798     Remember "0", feature
4799     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4802     doc.ClearSelection2 True
4803     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4805     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4807     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4808     Remember "1", feature
4809     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4812     doc.ClearSelection2 True
4813     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4814     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4816     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4817     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4826     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4829     doc.ClearSelection2 True
4830     StartSketch "XY", Nothing, 0.0#
4831     p = LocalPoint(0.0#, 0.0#, 0.0#)
4832     q = p
4833     p(0) = p(0) - 0.01#
4834     p(1) = p(1) - 0.015#
4835     q(0) = q(0) + 0.01#
4836     q(1) = q(1) + 0.015#
4837     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4838     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4840     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4841     EndEntity
4842     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4843     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4844     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4846     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4848     doc.SketchManager.InsertSketch True
4849     Set feature = NewestFeature()
4850     Remember "0", feature
4851     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4852     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4854     doc.ClearSelection2 True
4855     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4857     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4859     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4860     Remember "1", feature
4861     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4864     doc.ClearSelection2 True
4865     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4866     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4868     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
4869     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4877     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4880     doc.ClearSelection2 True
4881     StartSketch "XY", Nothing, 0.0#
4882     p = LocalPoint(0.0#, 0.0#, 0.0#)
4883     q = p
4884     p(0) = p(0) - 0.01#
4885     p(1) = p(1) - 0.015#
4886     q(0) = q(0) + 0.01#
4887     q(1) = q(1) + 0.015#
4888     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4889     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4891     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4892     EndEntity
4893     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4894     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4895     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4897     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4899     doc.SketchManager.InsertSketch True
4900     Set feature = NewestFeature()
4901     Remember "0", feature
4902     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4903     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4905     doc.ClearSelection2 True
4906     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4908     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4910     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4911     Remember "1", feature
4912     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4913     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4915     doc.ClearSelection2 True
4916     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4918     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4919     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4920     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4928     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4931     doc.ClearSelection2 True
4932     StartSketch "XY", Nothing, 0.0#
4933     p = LocalPoint(0.0#, 0.0#, 0.0#)
4934     q = p
4935     p(0) = p(0) - 0.01#
4936     p(1) = p(1) - 0.015#
4937     q(0) = q(0) + 0.01#
4938     q(1) = q(1) + 0.015#
4939     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4940     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4942     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4943     EndEntity
4944     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4945     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4946     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4948     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4950     doc.SketchManager.InsertSketch True
4951     Set feature = NewestFeature()
4952     Remember "0", feature
4953     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4956     doc.ClearSelection2 True
4957     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4959     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4961     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4962     Remember "1", feature
4963     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
4964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4966     doc.ClearSelection2 True
4967     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4969     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4970     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4971     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4979     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4982     doc.ClearSelection2 True
4983     StartSketch "XY", Nothing, 0.0#
4984     p = LocalPoint(0.0#, 0.0#, 0.0#)
4985     q = p
4986     p(0) = p(0) - 0.01#
4987     p(1) = p(1) - 0.015#
4988     q(0) = q(0) + 0.01#
4989     q(1) = q(1) + 0.015#
4990     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4991     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4993     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4994     EndEntity
4995     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4996     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4997     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4999     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5001     doc.SketchManager.InsertSketch True
5002     Set feature = NewestFeature()
5003     Remember "0", feature
5004     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5007     doc.ClearSelection2 True
5008     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5010     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5012     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5013     Remember "1", feature
5014     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5017     doc.ClearSelection2 True
5018     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5019     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5021     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5022     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5023     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5033     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5034     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5036     doc.ClearSelection2 True
5037     StartSketch "XY", Nothing, 0.0#
5038     p = LocalPoint(0.0#, 0.0#, 0.0#)
5039     q = p
5040     p(0) = p(0) - 0.01#
5041     p(1) = p(1) - 0.015#
5042     q(0) = q(0) + 0.01#
5043     q(1) = q(1) + 0.015#
5044     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5045     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5047     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5048     EndEntity
5049     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5050     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5051     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5053     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5055     doc.SketchManager.InsertSketch True
5056     Set feature = NewestFeature()
5057     Remember "0", feature
5058     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5061     doc.ClearSelection2 True
5062     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5064     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5066     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5067     Remember "1", feature
5068     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5069     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5071     doc.ClearSelection2 True
5072     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5073     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5074     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5075     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5077     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5078     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5079     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5080     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5081     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5091     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5092     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5094     doc.ClearSelection2 True
5095     StartSketch "XY", Nothing, 0.0#
5096     p = LocalPoint(0.0#, 0.0#, 0.0#)
5097     q = p
5098     p(0) = p(0) - 0.01#
5099     p(1) = p(1) - 0.015#
5100     q(0) = q(0) + 0.01#
5101     q(1) = q(1) + 0.015#
5102     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5103     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5105     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5106     EndEntity
5107     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5108     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5109     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5111     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5113     doc.SketchManager.InsertSketch True
5114     Set feature = NewestFeature()
5115     Remember "0", feature
5116     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5119     doc.ClearSelection2 True
5120     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5122     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5124     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5125     Remember "1", feature
5126     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5129     doc.ClearSelection2 True
5130     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5131     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5132     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5133     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5135     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5136     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5137     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5138     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5139     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5147     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5150     doc.ClearSelection2 True
5151     StartSketch "XY", Nothing, 0.0#
5152     p = LocalPoint(0.0#, 0.0#, 0.0#)
5153     q = p
5154     p(0) = p(0) - 0.01#
5155     p(1) = p(1) - 0.015#
5156     q(0) = q(0) + 0.01#
5157     q(1) = q(1) + 0.015#
5158     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5159     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5161     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5162     EndEntity
5163     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5164     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5165     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5167     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5169     doc.SketchManager.InsertSketch True
5170     Set feature = NewestFeature()
5171     Remember "0", feature
5172     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5175     doc.ClearSelection2 True
5176     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5178     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5180     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5181     Remember "1", feature
5182     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5185     doc.ClearSelection2 True
5186     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5188     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5189     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5190     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5198     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5201     doc.ClearSelection2 True
5202     StartSketch "XY", Nothing, 0.0#
5203     p = LocalPoint(0.0#, 0.0#, 0.0#)
5204     q = p
5205     p(0) = p(0) - 0.01#
5206     p(1) = p(1) - 0.015#
5207     q(0) = q(0) + 0.01#
5208     q(1) = q(1) + 0.015#
5209     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5210     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5212     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5213     EndEntity
5214     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5215     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5216     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5218     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5220     doc.SketchManager.InsertSketch True
5221     Set feature = NewestFeature()
5222     Remember "0", feature
5223     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5226     doc.ClearSelection2 True
5227     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5229     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5231     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5232     Remember "1", feature
5233     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5236     doc.ClearSelection2 True
5237     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5239     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5240     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5241     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5249     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5250     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5252     doc.ClearSelection2 True
5253     StartSketch "XY", Nothing, 0.0#
5254     p = LocalPoint(0.0#, 0.0#, 0.0#)
5255     q = p
5256     p(0) = p(0) - 0.01#
5257     p(1) = p(1) - 0.015#
5258     q(0) = q(0) + 0.01#
5259     q(1) = q(1) + 0.015#
5260     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5261     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5263     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5264     EndEntity
5265     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5266     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5267     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5269     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5271     doc.SketchManager.InsertSketch True
5272     Set feature = NewestFeature()
5273     Remember "0", feature
5274     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5275     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5277     doc.ClearSelection2 True
5278     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5280     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5282     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5283     Remember "1", feature
5284     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5287     doc.ClearSelection2 True
5288     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5289     If swMajor >= 34 Then
5290         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5292         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5295         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5297     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5298     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5306     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5309     doc.ClearSelection2 True
5310     StartSketch "XY", Nothing, 0.0#
5311     p = LocalPoint(0.0#, 0.0#, 0.0#)
5312     q = p
5313     p(0) = p(0) - 0.01#
5314     p(1) = p(1) - 0.015#
5315     q(0) = q(0) + 0.01#
5316     q(1) = q(1) + 0.015#
5317     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5318     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5320     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5321     EndEntity
5322     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5323     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5324     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5326     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5328     doc.SketchManager.InsertSketch True
5329     Set feature = NewestFeature()
5330     Remember "0", feature
5331     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5334     doc.ClearSelection2 True
5335     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5337     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5339     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5340     Remember "1", feature
5341     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5344     doc.ClearSelection2 True
5345     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5346     If swMajor >= 34 Then
5347         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5349         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5352         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5354     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5355     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
5398     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5401     doc.ClearSelection2 True
5402     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5403     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5404     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5412     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5415     doc.ClearSelection2 True
5416     StartSketch "XY", Nothing, 0.0#
5417     p = LocalPoint(0.0#, 0.0#, 0.0#)
5418     q = p
5419     p(0) = p(0) - 0.01#
5420     p(1) = p(1) - 0.015#
5421     q(0) = q(0) + 0.01#
5422     q(1) = q(1) + 0.015#
5423     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5424     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5426     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5427     EndEntity
5428     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5429     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5430     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5432     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5434     doc.SketchManager.InsertSketch True
5435     Set feature = NewestFeature()
5436     Remember "0", feature
5437     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5440     doc.ClearSelection2 True
5441     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5443     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5445     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5446     Remember "1", feature
5447     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5450     doc.ClearSelection2 True
5451     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5452     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5453     Remember "2", feature
End Sub

Private Sub Build17()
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
5496     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5499     doc.ClearSelection2 True
5500     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5502     doc.InsertFeatureShell 0.0015#, False
5503     Set feature = NewestFeature()
5504     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5506     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5507     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
5550     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5553     doc.ClearSelection2 True
5554     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5556     doc.InsertFeatureShell 0.002#, False
5557     Set feature = NewestFeature()
5558     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5560     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5561     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5572     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5575     doc.ClearSelection2 True
5576     StartSketch "XY", Nothing, 0.0#
5577     p = LocalPoint(0.0#, 0.0#, 0.0#)
5578     q = LocalPoint(0.06#, 0.04#, 0.0#)
5579     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5580     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5582     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5583     EndEntity
5584     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5585     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5586     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5588     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5590     doc.SketchManager.InsertSketch True
5591     Set feature = NewestFeature()
5592     Remember "0", feature
5593     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5594     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5596     doc.ClearSelection2 True
5597     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5599     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5601     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5602     Remember "1", feature
5603     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5606     doc.ClearSelection2 True
5607     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5608     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5610     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5611     Remember "hole", feature
5612     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5615     doc.ClearSelection2 True
5616     Set axis1 = WorldAxis(1, 0, 0)
5617     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5619     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5621     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5623     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5624     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5626     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5628     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5629     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5640     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5641     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5643     doc.ClearSelection2 True
5644     StartSketch "XY", Nothing, 0.0#
5645     p = LocalPoint(0.0#, 0.0#, 0.0#)
5646     q = LocalPoint(0.06#, 0.04#, 0.0#)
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
5661     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5664     doc.ClearSelection2 True
5665     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5667     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5669     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5670     Remember "1", feature
5671     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5672     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5674     doc.ClearSelection2 True
5675     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5676     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5678     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5679     Remember "hole", feature
5680     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5683     doc.ClearSelection2 True
5684     Set axis1 = WorldAxis(1, 0, 0)
5685     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5687     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5689     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5691     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5692     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5694     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5696     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5697     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5706     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5709     doc.ClearSelection2 True
5710     StartSketch "XY", Nothing, 0.0#
5711     p = LocalPoint(0.0#, 0.0#, 0.0#)
5712     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5713     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5715     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5716     EndEntity
5717     Require segment, "Sketch entity creation failed"
5718     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5720     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5722     doc.SketchManager.InsertSketch True
5723     Set feature = NewestFeature()
5724     Remember "0", feature
5725     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5728     doc.ClearSelection2 True
5729     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5731     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5733     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5734     Remember "1", feature
5735     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5738     doc.ClearSelection2 True
5739     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5740     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5742     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5743     Remember "hole", feature
5744     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5747     doc.ClearSelection2 True
5748     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5750     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5752     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5753     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5755     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5757     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
5758     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5767     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5768     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5770     doc.ClearSelection2 True
5771     StartSketch "XY", Nothing, 0.0#
5772     p = LocalPoint(0.0#, 0.0#, 0.0#)
5773     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5774     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5776     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5777     EndEntity
5778     Require segment, "Sketch entity creation failed"
5779     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5781     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5783     doc.SketchManager.InsertSketch True
5784     Set feature = NewestFeature()
5785     Remember "0", feature
5786     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5789     doc.ClearSelection2 True
5790     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5792     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5794     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5795     Remember "1", feature
5796     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5799     doc.ClearSelection2 True
5800     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5801     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5803     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5804     Remember "hole", feature
5805     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5808     doc.ClearSelection2 True
5809     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5811     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5813     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5814     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5816     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5818     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
5819     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5827     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5830     doc.ClearSelection2 True
5831     StartSketch "XY", Nothing, 0.0#
5832     p = LocalPoint(0.0#, 0.0#, 0.0#)
5833     q = p
5834     p(0) = p(0) - 0.01#
5835     p(1) = p(1) - 0.015#
5836     q(0) = q(0) + 0.01#
5837     q(1) = q(1) + 0.015#
5838     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5839     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5841     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5842     EndEntity
5843     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5844     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5845     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5849     doc.SketchManager.InsertSketch True
5850     Set feature = NewestFeature()
5851     Remember "0", feature
5852     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5855     doc.ClearSelection2 True
5856     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5858     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5860     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5861     Remember "1", feature
5862     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5865     doc.ClearSelection2 True
5866     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5867     p = LocalPoint(0.0#, 0.015#, 0.005#)
5868     q = p
5869     p(0) = p(0) - 0.0025#
5870     p(1) = p(1) - 0.0025#
5871     q(0) = q(0) + 0.0025#
5872     q(1) = q(1) + 0.0025#
5873     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5874     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5876     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5877     EndEntity
5878     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5879     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5880     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5882     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5884     doc.SketchManager.InsertSketch True
5885     Set feature = NewestFeature()
5886     Remember "boss_profile", feature
5887     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5890     doc.ClearSelection2 True
5891     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5893     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5895     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5896     Remember "boss", feature
5897     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5900     doc.ClearSelection2 True
5901     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5903     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5905     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5906     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5908     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5910     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5911     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5919     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5922     doc.ClearSelection2 True
5923     StartSketch "XY", Nothing, 0.0#
5924     p = LocalPoint(0.0#, 0.0#, 0.0#)
5925     q = p
5926     p(0) = p(0) - 0.01#
5927     p(1) = p(1) - 0.015#
5928     q(0) = q(0) + 0.01#
5929     q(1) = q(1) + 0.015#
5930     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5931     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5933     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5934     EndEntity
5935     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5936     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5937     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5939     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5941     doc.SketchManager.InsertSketch True
5942     Set feature = NewestFeature()
5943     Remember "0", feature
5944     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5947     doc.ClearSelection2 True
5948     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5950     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5952     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5953     Remember "1", feature
5954     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5957     doc.ClearSelection2 True
5958     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5959     p = LocalPoint(0.0#, 0.015#, 0.005#)
5960     q = p
5961     p(0) = p(0) - 0.003#
5962     p(1) = p(1) - 0.0025#
5963     q(0) = q(0) + 0.003#
5964     q(1) = q(1) + 0.0025#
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
5978     Remember "boss_profile", feature
5979     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5982     doc.ClearSelection2 True
5983     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5985     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5987     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5988     Remember "boss", feature
5989     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5992     doc.ClearSelection2 True
5993     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5995     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5997     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5998     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6000     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6002     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6003     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6012     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6015     doc.ClearSelection2 True
6016     StartSketch "XY", Nothing, 0.0#
6017     p = LocalPoint(0.0#, 0.0#, 0.0#)
6018     q = LocalPoint(0.03#, 0.0#, 0.0#)
6019     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6020     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6022     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6023     EndEntity
6024     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6026     segment.ConstructionGeometry = False
6027     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6028     p = LocalPoint(0.03#, 0.0#, 0.0#)
6029     q = LocalPoint(0.04#, 0.01#, 0.0#)
6030     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6031     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6032     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6034     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6035     EndEntity
6036     Require segment, "Sketch entity creation failed"
6037     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6038     p = LocalPoint(0.04#, 0.01#, 0.0#)
6039     q = LocalPoint(0.04#, 0.03#, 0.0#)
6040     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6041     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6043     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6044     EndEntity
6045     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6047     segment.ConstructionGeometry = False
6048     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6050     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6052     doc.SketchManager.InsertSketch True
6053     Set feature = NewestFeature()
6054     Remember "path", feature
6055     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6058     doc.ClearSelection2 True
6059     StartSketch "YZ", Nothing, 0.0#
6060     p = LocalPoint(0.0#, 0.0#, 0.0#)
6061     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6062     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6064     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6065     EndEntity
6066     Require segment, "Sketch entity creation failed"
6067     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6069     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6071     doc.SketchManager.InsertSketch True
6072     Set feature = NewestFeature()
6073     Remember "profile", feature
6074     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6077     doc.ClearSelection2 True
6078     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6080     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6081     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6083     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6085     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6086     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6095     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6098     doc.ClearSelection2 True
6099     StartSketch "XY", Nothing, 0.0#
6100     p = LocalPoint(0.0#, 0.0#, 0.0#)
6101     q = LocalPoint(0.03#, 0.0#, 0.0#)
6102     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6103     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6105     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6106     EndEntity
6107     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6109     segment.ConstructionGeometry = False
6110     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6111     p = LocalPoint(0.03#, 0.0#, 0.0#)
6112     q = LocalPoint(0.04#, 0.01#, 0.0#)
6113     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6114     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6115     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6117     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6118     EndEntity
6119     Require segment, "Sketch entity creation failed"
6120     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6121     p = LocalPoint(0.04#, 0.01#, 0.0#)
6122     q = LocalPoint(0.04#, 0.03#, 0.0#)
6123     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6124     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6126     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6127     EndEntity
6128     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6130     segment.ConstructionGeometry = False
6131     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6133     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6135     doc.SketchManager.InsertSketch True
6136     Set feature = NewestFeature()
6137     Remember "path", feature
6138     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6139     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6141     doc.ClearSelection2 True
6142     StartSketch "YZ", Nothing, 0.0#
6143     p = LocalPoint(0.0#, 0.0#, 0.0#)
6144     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6145     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6147     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6148     EndEntity
6149     Require segment, "Sketch entity creation failed"
6150     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6152     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6154     doc.SketchManager.InsertSketch True
6155     Set feature = NewestFeature()
6156     Remember "profile", feature
6157     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6160     doc.ClearSelection2 True
6161     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6163     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6164     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6166     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6168     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6169     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6178     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6181     doc.ClearSelection2 True
6182     StartSketch "XY", Nothing, 0.0#
6183     p = LocalPoint(0.0#, 0.0#, 0.0#)
6184     q = p
6185     p(0) = p(0) - 0.01#
6186     p(1) = p(1) - 0.01#
6187     q(0) = q(0) + 0.01#
6188     q(1) = q(1) + 0.01#
6189     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6190     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6192     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6193     EndEntity
6194     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6195     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6196     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6198     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6200     doc.SketchManager.InsertSketch True
6201     Set feature = NewestFeature()
6202     Remember "bottom", feature
6203     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6206     doc.ClearSelection2 True
6207     StartSketch "XY", Nothing, 0.03#
6208     p = LocalPoint(0.0#, 0.0#, 0.03#)
6209     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6210     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6212     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6213     EndEntity
6214     Require segment, "Sketch entity creation failed"
6215     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6217     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6219     doc.SketchManager.InsertSketch True
6220     Set feature = NewestFeature()
6221     Remember "top", feature
6222     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6223     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6225     doc.ClearSelection2 True
6226     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6228     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6229     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6231     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6233     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6234     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6243     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6244     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6246     doc.ClearSelection2 True
6247     StartSketch "XY", Nothing, 0.0#
6248     p = LocalPoint(0.0#, 0.0#, 0.0#)
6249     q = p
6250     p(0) = p(0) - 0.01#
6251     p(1) = p(1) - 0.01#
6252     q(0) = q(0) + 0.01#
6253     q(1) = q(1) + 0.01#
6254     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6255     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6257     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6258     EndEntity
6259     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6260     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6261     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6263     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6265     doc.SketchManager.InsertSketch True
6266     Set feature = NewestFeature()
6267     Remember "bottom", feature
6268     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6271     doc.ClearSelection2 True
6272     StartSketch "XY", Nothing, 0.04#
6273     p = LocalPoint(0.0#, 0.0#, 0.04#)
6274     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6275     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6277     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6278     EndEntity
6279     Require segment, "Sketch entity creation failed"
6280     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6282     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6284     doc.SketchManager.InsertSketch True
6285     Set feature = NewestFeature()
6286     Remember "top", feature
6287     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6290     doc.ClearSelection2 True
6291     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6293     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6294     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6296     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6298     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6299     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6308     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6311     doc.ClearSelection2 True
6312     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6314     Set feature = doc.FirstFeature()
6315     Remember "0", feature
6316     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6319     doc.ClearSelection2 True
6320     StartSketch "XY", Nothing, 0.0#
6321     p = LocalPoint(0.0#, 0.0#, 0.0#)
6322     q = p
6323     p(0) = p(0) - 0.01#
6324     p(1) = p(1) - 0.015#
6325     q(0) = q(0) + 0.01#
6326     q(1) = q(1) + 0.015#
6327     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6328     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6330     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6331     EndEntity
6332     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6333     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6334     Set widthDimension = lastDimension
6335     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6337     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6339     doc.SketchManager.InsertSketch True
6340     Set feature = NewestFeature()
6341     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6342     Set widthDimension = Nothing
6343     Remember "1", feature
6344     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6347     doc.ClearSelection2 True
6348     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6350     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6352     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6353     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6355     Set display = feature.GetFirstDisplayDimension()
6356     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6358     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6359     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6368     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6371     doc.ClearSelection2 True
6372     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6374     Set feature = doc.FirstFeature()
6375     Remember "0", feature
6376     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6379     doc.ClearSelection2 True
6380     StartSketch "XY", Nothing, 0.0#
6381     p = LocalPoint(0.0#, 0.0#, 0.0#)
6382     q = p
6383     p(0) = p(0) - 0.0125#
6384     p(1) = p(1) - 0.015#
6385     q(0) = q(0) + 0.0125#
6386     q(1) = q(1) + 0.015#
6387     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6388     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6390     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6391     EndEntity
6392     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6393     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6394     Set widthDimension = lastDimension
6395     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6397     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6399     doc.SketchManager.InsertSketch True
6400     Set feature = NewestFeature()
6401     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6402     Set widthDimension = Nothing
6403     Remember "1", feature
6404     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6407     doc.ClearSelection2 True
6408     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6410     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6412     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6413     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6415     Set display = feature.GetFirstDisplayDimension()
6416     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6418     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6419     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6426     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6429     doc.ClearSelection2 True
6430     StartSketch "XY", Nothing, 0.015#
6431     p = LocalPoint(0.0#, 0.0#, 0.015#)
6432     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6433     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6435     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6436     EndEntity
6437     Require segment, "Sketch entity creation failed"
6438     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6440     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6442     doc.SketchManager.InsertSketch True
6443     Set feature = NewestFeature()
6444     Remember "0", feature
6445     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6448     doc.ClearSelection2 True
6449     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6451     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6453     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6454     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6461     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6464     doc.ClearSelection2 True
6465     StartSketch "XY", Nothing, 0.02#
6466     p = LocalPoint(0.0#, 0.0#, 0.02#)
6467     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6468     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6470     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6471     EndEntity
6472     Require segment, "Sketch entity creation failed"
6473     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6475     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6477     doc.SketchManager.InsertSketch True
6478     Set feature = NewestFeature()
6479     Remember "0", feature
6480     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6483     doc.ClearSelection2 True
6484     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6486     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6488     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6489     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6497     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6498     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6500     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6502     doc.SketchManager.Insert3DSketch True
6503     p = Array(0.0#, 0.0#, 0.0#)
6504     q = Array(0.02#, 0.0#, 0.0#)
6505     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6506     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6508     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6509     EndEntity
6510     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6512     segment.ConstructionGeometry = False
6513     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6514     p = Array(0.02#, 0.0#, 0.0#)
6515     q = Array(0.02#, 0.02#, 0.01#)
6516     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6517     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6519     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6520     EndEntity
6521     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6523     segment.ConstructionGeometry = False
6524     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6526     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6528     doc.SketchManager.Insert3DSketch True
6529     Set feature = NewestFeature()
6530     Remember "path", feature
6531     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6534     doc.ClearSelection2 True
6535     StartSketch "YZ", Nothing, 0.0#
6536     p = LocalPoint(0.0#, 0.0#, 0.0#)
6537     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6538     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6540     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6541     EndEntity
6542     Require segment, "Sketch entity creation failed"
6543     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6545     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6547     doc.SketchManager.InsertSketch True
6548     Set feature = NewestFeature()
6549     Remember "profile", feature
6550     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6553     doc.ClearSelection2 True
6554     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6556     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6557     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6559     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6561     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6562     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6570     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6573     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6575     doc.SketchManager.Insert3DSketch True
6576     p = Array(0.0#, 0.0#, 0.0#)
6577     q = Array(0.02#, 0.0#, 0.0#)
6578     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6579     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6581     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6582     EndEntity
6583     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6585     segment.ConstructionGeometry = False
6586     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6587     p = Array(0.02#, 0.0#, 0.0#)
6588     q = Array(0.02#, 0.02#, 0.015#)
6589     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6590     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6592     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6593     EndEntity
6594     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6596     segment.ConstructionGeometry = False
6597     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6599     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6601     doc.SketchManager.Insert3DSketch True
6602     Set feature = NewestFeature()
6603     Remember "path", feature
6604     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6607     doc.ClearSelection2 True
6608     StartSketch "YZ", Nothing, 0.0#
6609     p = LocalPoint(0.0#, 0.0#, 0.0#)
6610     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6611     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6613     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6614     EndEntity
6615     Require segment, "Sketch entity creation failed"
6616     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6618     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6620     doc.SketchManager.InsertSketch True
6621     Set feature = NewestFeature()
6622     Remember "profile", feature
6623     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6626     doc.ClearSelection2 True
6627     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6629     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6630     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6632     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6634     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6635     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6644     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6645     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6647     doc.ClearSelection2 True
6648     StartSketch "XY", Nothing, 0.0#
6649     p = LocalPoint(0.0#, 0.0#, 0.0#)
6650     q = p
6651     p(0) = p(0) - 0.01#
6652     p(1) = p(1) - 0.015#
6653     q(0) = q(0) + 0.01#
6654     q(1) = q(1) + 0.015#
6655     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6656     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6658     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6659     EndEntity
6660     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6661     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6662     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6664     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6666     doc.SketchManager.InsertSketch True
6667     Set feature = NewestFeature()
6668     Remember "0", feature
6669     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6672     doc.ClearSelection2 True
6673     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6675     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6677     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6678     Remember "1", feature
6679     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6682     doc.ClearSelection2 True
6683     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6685     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6687     doc.GraphicsRedraw2
6688     Set feature = lastFeature
6689     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6698     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6701     doc.ClearSelection2 True
6702     StartSketch "XY", Nothing, 0.0#
6703     p = LocalPoint(0.0#, 0.0#, 0.0#)
6704     q = p
6705     p(0) = p(0) - 0.01#
6706     p(1) = p(1) - 0.015#
6707     q(0) = q(0) + 0.01#
6708     q(1) = q(1) + 0.015#
6709     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6710     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6712     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6713     EndEntity
6714     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6715     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6716     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6718     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6720     doc.SketchManager.InsertSketch True
6721     Set feature = NewestFeature()
6722     Remember "0", feature
6723     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6726     doc.ClearSelection2 True
6727     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6729     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6731     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6732     Remember "1", feature
6733     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6736     doc.ClearSelection2 True
6737     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6739     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6741     doc.GraphicsRedraw2
6742     Set feature = lastFeature
6743     Remember "2", feature
6744     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
6745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6747     doc.ClearSelection2 True
6748     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6750     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6752     doc.GraphicsRedraw2
6753     Set feature = lastFeature
6754     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6761     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6762     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6764     doc.ClearSelection2 True
6765     StartSketch "XY", Nothing, 0.0#
6766     p = LocalPoint(0.0#, 0.0#, 0.0#)
6767     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6768     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6770     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6771     EndEntity
6772     Require segment, "Sketch entity creation failed"
6773     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6775     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6777     doc.SketchManager.InsertSketch True
6778     Set feature = NewestFeature()
6779     Remember "0", feature
6780     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6781     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6783     doc.ClearSelection2 True
6784     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6786     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6788     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6789     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6797     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6800     doc.ClearSelection2 True
6801     StartSketch "XY", Nothing, 0.0#
6802     p = LocalPoint(0.0#, 0.0#, 0.0#)
6803     q = LocalPoint(0.1#, 0.06#, 0.0#)
6804     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6805     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6807     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6808     EndEntity
6809     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6810     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6811     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6813     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6815     doc.SketchManager.InsertSketch True
6816     Set feature = NewestFeature()
6817     Remember "0", feature
6818     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6821     doc.ClearSelection2 True
6822     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6823     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6831     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6834     doc.ClearSelection2 True
6835     StartSketch "XY", Nothing, 0.0#
6836     p = LocalPoint(0.0#, 0.0#, 0.0#)
6837     q = LocalPoint(0.1#, 0.06#, 0.0#)
6838     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6839     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6841     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6842     EndEntity
6843     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6844     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6845     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6849     doc.SketchManager.InsertSketch True
6850     Set feature = NewestFeature()
6851     Remember "0", feature
6852     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6855     doc.ClearSelection2 True
6856     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
6857     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6866     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6869     doc.ClearSelection2 True
6870     StartSketch "XY", Nothing, 0.0#
6871     p = LocalPoint(0.0#, 0.0#, 0.0#)
6872     q = LocalPoint(0.1#, 0.06#, 0.0#)
6873     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6874     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6876     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6877     EndEntity
6878     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6879     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6880     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6882     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6884     doc.SketchManager.InsertSketch True
6885     Set feature = NewestFeature()
6886     Remember "0", feature
6887     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6890     doc.ClearSelection2 True
6891     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6892     Remember "1", feature
6893     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6896     doc.ClearSelection2 True
6897     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6898     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6899     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6908     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6909     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6911     doc.ClearSelection2 True
6912     StartSketch "XY", Nothing, 0.0#
6913     p = LocalPoint(0.0#, 0.0#, 0.0#)
6914     q = LocalPoint(0.1#, 0.06#, 0.0#)
6915     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6916     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6918     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6919     EndEntity
6920     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6921     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6922     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6924     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6926     doc.SketchManager.InsertSketch True
6927     Set feature = NewestFeature()
6928     Remember "0", feature
6929     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6930     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6932     doc.ClearSelection2 True
6933     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6934     Remember "1", feature
6935     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6938     doc.ClearSelection2 True
6939     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6940     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6941     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6950     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6953     doc.ClearSelection2 True
6954     StartSketch "XY", Nothing, 0.0#
6955     p = LocalPoint(0.0#, 0.0#, 0.0#)
6956     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
6971     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6972     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6974     doc.ClearSelection2 True
6975     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6976     Remember "1", feature
6977     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6978     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6980     doc.ClearSelection2 True
6981     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6982     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6983     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6992     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6993     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6995     doc.ClearSelection2 True
6996     StartSketch "XY", Nothing, 0.0#
6997     p = LocalPoint(0.0#, 0.0#, 0.0#)
6998     q = LocalPoint(0.1#, 0.06#, 0.0#)
6999     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7000     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7002     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7003     EndEntity
7004     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7005     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7006     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7008     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7010     doc.SketchManager.InsertSketch True
7011     Set feature = NewestFeature()
7012     Remember "0", feature
7013     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7016     doc.ClearSelection2 True
7017     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7018     Remember "1", feature
7019     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7020     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7022     doc.ClearSelection2 True
7023     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7024     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7025     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7034     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7037     doc.ClearSelection2 True
7038     StartSketch "XY", Nothing, 0.0#
7039     p = LocalPoint(0.0#, 0.0#, 0.0#)
7040     q = LocalPoint(0.1#, 0.06#, 0.0#)
7041     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7042     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7044     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7045     EndEntity
7046     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7047     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7048     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7050     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7052     doc.SketchManager.InsertSketch True
7053     Set feature = NewestFeature()
7054     Remember "0", feature
7055     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7058     doc.ClearSelection2 True
7059     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7060     Remember "1", feature
7061     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7062     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7064     doc.ClearSelection2 True
7065     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7066     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7067     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7077     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7080     doc.ClearSelection2 True
7081     StartSketch "XY", Nothing, 0.0#
7082     p = LocalPoint(0.0#, 0.0#, 0.0#)
7083     q = LocalPoint(0.1#, 0.06#, 0.0#)
7084     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7085     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7087     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7088     EndEntity
7089     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7090     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7091     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7093     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7095     doc.SketchManager.InsertSketch True
7096     Set feature = NewestFeature()
7097     Remember "0", feature
7098     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7101     doc.ClearSelection2 True
7102     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7103     Remember "1", feature
7104     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7107     doc.ClearSelection2 True
7108     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7109     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7110     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7111     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7121     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7124     doc.ClearSelection2 True
7125     StartSketch "XY", Nothing, 0.0#
7126     p = LocalPoint(0.0#, 0.0#, 0.0#)
7127     q = LocalPoint(0.1#, 0.06#, 0.0#)
7128     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7129     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7131     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7132     EndEntity
7133     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7134     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7135     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7137     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7139     doc.SketchManager.InsertSketch True
7140     Set feature = NewestFeature()
7141     Remember "0", feature
7142     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7145     doc.ClearSelection2 True
7146     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7147     Remember "1", feature
7148     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7151     doc.ClearSelection2 True
7152     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7153     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7154     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7155     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7164     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7167     doc.ClearSelection2 True
7168     StartSketch "XY", Nothing, 0.0#
7169     p = LocalPoint(0.0#, 0.0#, 0.0#)
7170     q = LocalPoint(0.1#, 0.06#, 0.0#)
7171     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7172     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7174     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7175     EndEntity
7176     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7177     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7178     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7180     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7182     doc.SketchManager.InsertSketch True
7183     Set feature = NewestFeature()
7184     Remember "0", feature
7185     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7188     doc.ClearSelection2 True
7189     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7190     Remember "1", feature
7191     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7192     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7194     doc.ClearSelection2 True
7195     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7196     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7197     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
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
7237     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7240     doc.ClearSelection2 True
7241     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7242     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7243     Set flangeEdges(0) = segment
7244     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7245     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7246     Set flangeEdges(1) = segment
7247     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7248     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7249     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7250     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7259     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7260     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7262     doc.ClearSelection2 True
7263     StartSketch "XY", Nothing, 0.0#
7264     p = LocalPoint(0.0#, 0.0#, 0.0#)
7265     q = LocalPoint(0.1#, 0.06#, 0.0#)
7266     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7267     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7269     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7270     EndEntity
7271     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7272     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7273     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7275     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7277     doc.SketchManager.InsertSketch True
7278     Set feature = NewestFeature()
7279     Remember "0", feature
7280     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7283     doc.ClearSelection2 True
7284     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7285     Remember "1", feature
7286     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7289     doc.ClearSelection2 True
7290     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7291     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7292     Set flangeEdges(0) = segment
7293     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7294     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7295     Set flangeEdges(1) = segment
7296     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7297     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7298     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7299     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7308     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7311     doc.ClearSelection2 True
7312     StartSketch "XY", Nothing, 0.0#
7313     p = LocalPoint(0.0#, 0.0#, 0.0#)
7314     q = LocalPoint(0.1#, 0.06#, 0.0#)
7315     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7316     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7318     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7319     EndEntity
7320     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7321     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7322     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7324     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7326     doc.SketchManager.InsertSketch True
7327     Set feature = NewestFeature()
7328     Remember "0", feature
7329     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7332     doc.ClearSelection2 True
7333     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7334     Remember "1", feature
7335     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7338     doc.ClearSelection2 True
7339     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7340     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7341     Set flangeEdges(0) = segment
7342     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7343     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7344     Set flangeEdges(1) = segment
7345     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7346     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7347     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7348     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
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
7378     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7381     doc.ClearSelection2 True
7382     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7383     Remember "1", feature
7384     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7385     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7387     doc.ClearSelection2 True
7388     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7389     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7390     Set flangeEdges(0) = segment
7391     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7392     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7393     Set flangeEdges(1) = segment
7394     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7395     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7396     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7397     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7406     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7409     doc.ClearSelection2 True
7410     StartSketch "XY", Nothing, 0.0#
7411     p = LocalPoint(0.0#, 0.0#, 0.0#)
7412     q = LocalPoint(0.1#, 0.06#, 0.0#)
7413     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7414     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7416     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7417     EndEntity
7418     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7419     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7420     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7422     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7424     doc.SketchManager.InsertSketch True
7425     Set feature = NewestFeature()
7426     Remember "0", feature
7427     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7430     doc.ClearSelection2 True
7431     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7432     Remember "1", feature
7433     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7436     doc.ClearSelection2 True
7437     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7438     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7439     Set flangeEdges(0) = segment
7440     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7441     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7442     Set flangeEdges(1) = segment
7443     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7444     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7445     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7446     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7455     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7456     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7458     doc.ClearSelection2 True
7459     StartSketch "XY", Nothing, 0.0#
7460     p = LocalPoint(0.0#, 0.0#, 0.0#)
7461     q = LocalPoint(0.1#, 0.06#, 0.0#)
7462     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7463     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7465     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7466     EndEntity
7467     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7468     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7469     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7471     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7473     doc.SketchManager.InsertSketch True
7474     Set feature = NewestFeature()
7475     Remember "0", feature
7476     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7479     doc.ClearSelection2 True
7480     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7481     Remember "1", feature
7482     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7483     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7485     doc.ClearSelection2 True
7486     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7487     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7488     Set flangeEdges(0) = segment
7489     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7490     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7491     Set flangeEdges(1) = segment
7492     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7493     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7494     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7495     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7504     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7505     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7507     doc.ClearSelection2 True
7508     StartSketch "XY", Nothing, 0.0#
7509     p = LocalPoint(0.0#, 0.0#, 0.0#)
7510     q = LocalPoint(0.1#, 0.06#, 0.0#)
7511     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7512     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7514     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7515     EndEntity
7516     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7517     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7518     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7520     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7522     doc.SketchManager.InsertSketch True
7523     Set feature = NewestFeature()
7524     Remember "0", feature
7525     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7528     doc.ClearSelection2 True
7529     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7530     Remember "1", feature
7531     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7534     doc.ClearSelection2 True
7535     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7536     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7537     Remember "2", feature
7538     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7541     doc.ClearSelection2 True
7542     p = Array(0.05#, 0.06#, 0.022#)
7543     p(2) = FlangeTop(p(2), 2, 1)
7544     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1)
7545     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7554     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7557     doc.ClearSelection2 True
7558     StartSketch "XY", Nothing, 0.0#
7559     p = LocalPoint(0.0#, 0.0#, 0.0#)
7560     q = LocalPoint(0.1#, 0.06#, 0.0#)
7561     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7562     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7564     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7565     EndEntity
7566     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7567     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7568     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7570     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7572     doc.SketchManager.InsertSketch True
7573     Set feature = NewestFeature()
7574     Remember "0", feature
7575     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7576     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7578     doc.ClearSelection2 True
7579     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7580     Remember "1", feature
7581     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7584     doc.ClearSelection2 True
7585     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7586     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7587     Remember "2", feature
7588     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7591     doc.ClearSelection2 True
7592     p = Array(0.05#, 0.06#, 0.022#)
7593     p(2) = FlangeTop(p(2), 2, 1)
7594     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1)
7595     Remember "3", feature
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
7616     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7619     doc.ClearSelection2 True
7620     StartSketch "XY", Nothing, 0.0#
7621     p = LocalPoint(0.0#, 0.0#, 0.0#)
7622     q = LocalPoint(0.1#, 0.06#, 0.0#)
7623     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7624     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7626     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7627     EndEntity
7628     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7629     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7630     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7632     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7634     doc.SketchManager.InsertSketch True
7635     Set feature = NewestFeature()
7636     Remember "0", feature
7637     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7640     doc.ClearSelection2 True
7641     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7642     Remember "1", feature
7643     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7646     doc.ClearSelection2 True
7647     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7648     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7649     Remember "2", feature
7650     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7651     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7653     doc.ClearSelection2 True
7654     p = Array(0.05#, 0.06#, 0.022#)
7655     p(2) = FlangeTop(p(2), 2, 1)
7656     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1)
7657     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7666     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7667     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7669     doc.ClearSelection2 True
7670     StartSketch "XY", Nothing, 0.0#
7671     p = LocalPoint(0.0#, 0.0#, 0.0#)
7672     q = LocalPoint(0.1#, 0.06#, 0.0#)
7673     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7674     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7676     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7677     EndEntity
7678     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7679     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7680     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7682     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7684     doc.SketchManager.InsertSketch True
7685     Set feature = NewestFeature()
7686     Remember "0", feature
7687     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7690     doc.ClearSelection2 True
7691     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7692     Remember "1", feature
7693     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7696     doc.ClearSelection2 True
7697     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7698     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7699     Remember "2", feature
7700     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7703     doc.ClearSelection2 True
7704     p = Array(0.05#, 0.06#, 0.022#)
7705     p(2) = FlangeTop(p(2), 2, 1)
7706     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1)
7707     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7716     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7719     doc.ClearSelection2 True
7720     StartSketch "XY", Nothing, 0.0#
7721     p = LocalPoint(0.0#, 0.0#, 0.0#)
7722     q = LocalPoint(0.1#, 0.06#, 0.0#)
7723     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7724     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7726     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7727     EndEntity
7728     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7729     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7730     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7732     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7734     doc.SketchManager.InsertSketch True
7735     Set feature = NewestFeature()
7736     Remember "0", feature
7737     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7738     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7740     doc.ClearSelection2 True
7741     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7742     Remember "1", feature
7743     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7746     doc.ClearSelection2 True
7747     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7748     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7749     Set flangeEdges(0) = segment
7750     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7751     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7752     Set flangeEdges(1) = segment
7753     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7754     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7755     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7756     Remember "2", feature
7757     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7760     doc.ClearSelection2 True
7761     Set feature = FoldedFlatPattern()
7762     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7771     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7772     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7774     doc.ClearSelection2 True
7775     StartSketch "XY", Nothing, 0.0#
7776     p = LocalPoint(0.0#, 0.0#, 0.0#)
7777     q = LocalPoint(0.1#, 0.06#, 0.0#)
7778     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7779     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7781     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7782     EndEntity
7783     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7784     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7785     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7787     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7789     doc.SketchManager.InsertSketch True
7790     Set feature = NewestFeature()
7791     Remember "0", feature
7792     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7795     doc.ClearSelection2 True
7796     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7797     Remember "1", feature
7798     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7801     doc.ClearSelection2 True
7802     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7803     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
7804     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7813     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7816     doc.ClearSelection2 True
7817     StartSketch "XY", Nothing, 0.0#
7818     p = LocalPoint(0.0#, 0.0#, 0.0#)
7819     q = LocalPoint(0.1#, 0.06#, 0.0#)
7820     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7821     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7823     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7824     EndEntity
7825     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7826     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7827     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7829     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7831     doc.SketchManager.InsertSketch True
7832     Set feature = NewestFeature()
7833     Remember "0", feature
7834     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7835     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7837     doc.ClearSelection2 True
7838     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7839     Remember "1", feature
7840     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7843     doc.ClearSelection2 True
7844     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7845     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7846     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7855     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7858     doc.ClearSelection2 True
7859     StartSketch "XY", Nothing, 0.0#
7860     p = LocalPoint(0.0#, 0.0#, 0.0#)
7861     q = LocalPoint(0.1#, 0.06#, 0.0#)
7862     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7863     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7865     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7866     EndEntity
7867     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7868     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7869     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7871     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7873     doc.SketchManager.InsertSketch True
7874     Set feature = NewestFeature()
7875     Remember "0", feature
7876     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7877     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7879     doc.ClearSelection2 True
7880     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7881     Remember "1", feature
7882     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7885     doc.ClearSelection2 True
7886     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7887     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7888     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7897     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7900     doc.ClearSelection2 True
7901     StartSketch "XY", Nothing, 0.0#
7902     p = LocalPoint(0.0#, 0.0#, 0.0#)
7903     q = LocalPoint(0.1#, 0.06#, 0.0#)
7904     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7905     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7907     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7908     EndEntity
7909     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7910     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7911     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7913     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7915     doc.SketchManager.InsertSketch True
7916     Set feature = NewestFeature()
7917     Remember "0", feature
7918     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7921     doc.ClearSelection2 True
7922     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7923     Remember "1", feature
7924     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7927     doc.ClearSelection2 True
7928     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7929     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
7930     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7938     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7939     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7941     doc.ClearSelection2 True
7942     StartSketch "XY", Nothing, 0.0#
7943     p = LocalPoint(0.0#, 0.0#, 0.0#)
7944     q = LocalPoint(0.1#, 0.06#, 0.0#)
7945     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7946     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7948     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7949     EndEntity
7950     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7951     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7952     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7954     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7956     doc.SketchManager.InsertSketch True
7957     Set feature = NewestFeature()
7958     Remember "0", feature
7959     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7962     doc.ClearSelection2 True
7963     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7964     Remember "1", feature
7965     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7968     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7970     doc.ClearSelection2 True
7971     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7972     Set feature = BreakCornerFeature(0.003#)
7973     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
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
8008     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8011     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8013     doc.ClearSelection2 True
8014     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8015     Set feature = BreakCornerFeature(0.005#)
8016     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8024     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8027     doc.ClearSelection2 True
8028     StartSketch "XY", Nothing, 0.0#
8029     p = LocalPoint(0.0#, 0.0#, 0.0#)
8030     q = LocalPoint(0.1#, 0.06#, 0.0#)
8031     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8032     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8034     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8035     EndEntity
8036     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8037     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8038     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8040     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8042     doc.SketchManager.InsertSketch True
8043     Set feature = NewestFeature()
8044     Remember "0", feature
8045     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8048     doc.ClearSelection2 True
8049     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8050     Remember "1", feature
8051     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8054     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8056     doc.ClearSelection2 True
8057     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8058     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8059     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8060     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8061     Set feature = BreakCornerFeature(0.003#)
8062     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8071     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8074     doc.ClearSelection2 True
8075     StartSketch "XY", Nothing, 0.0#
8076     p = LocalPoint(0.0#, 0.0#, 0.0#)
8077     q = LocalPoint(0.1#, 0.06#, 0.0#)
8078     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8079     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8081     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8082     EndEntity
8083     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8084     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8085     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8087     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8089     doc.SketchManager.InsertSketch True
8090     Set feature = NewestFeature()
8091     Remember "0", feature
8092     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8095     doc.ClearSelection2 True
8096     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8097     Remember "1", feature
8098     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8101     doc.ClearSelection2 True
8102     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8103     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8105     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8106     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
8144     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8145     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8147     doc.ClearSelection2 True
8148     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8149     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8151     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8152     Remember "hole", feature
8153     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8156     doc.ClearSelection2 True
8157     Set axis1 = WorldAxis(1, 0, 0)
8158     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8160     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8162     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8164     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8165     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8167     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8169     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8170     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8181     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8184     doc.ClearSelection2 True
8185     StartSketch "XY", Nothing, 0.0#
8186     p = LocalPoint(0.0#, 0.0#, 0.0#)
8187     q = LocalPoint(0.1#, 0.06#, 0.0#)
8188     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8189     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8191     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8192     EndEntity
8193     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8194     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8195     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8197     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8199     doc.SketchManager.InsertSketch True
8200     Set feature = NewestFeature()
8201     Remember "0", feature
8202     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8205     doc.ClearSelection2 True
8206     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8207     Remember "1", feature
8208     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8211     doc.ClearSelection2 True
8212     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8213     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8215     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8216     Remember "hole", feature
8217     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8220     doc.ClearSelection2 True
8221     Set axis1 = WorldAxis(1, 0, 0)
8222     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8224     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8226     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8228     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8229     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8231     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8233     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8234     Remember "pattern", feature
8235     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8238     doc.ClearSelection2 True
8239     Set feature = ReferencePlane("YZ", 0.05#)
8240     Remember "4", feature
8241     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8244     doc.ClearSelection2 True
8245     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8247     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8249     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8250     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8252     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8253     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8255     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8257     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8258     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8269     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8272     doc.ClearSelection2 True
8273     StartSketch "XY", Nothing, 0.0#
8274     p = LocalPoint(0.0#, 0.0#, 0.0#)
8275     q = LocalPoint(0.1#, 0.06#, 0.0#)
8276     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8277     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8279     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8280     EndEntity
8281     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8282     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8283     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8285     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8287     doc.SketchManager.InsertSketch True
8288     Set feature = NewestFeature()
8289     Remember "0", feature
8290     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8293     doc.ClearSelection2 True
8294     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8295     Remember "1", feature
8296     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8299     doc.ClearSelection2 True
8300     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8301     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8303     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8304     Remember "hole", feature
8305     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8308     doc.ClearSelection2 True
8309     Set axis1 = WorldAxis(1, 0, 0)
8310     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8312     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8314     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8316     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8317     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8319     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8321     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8322     Remember "pattern", feature
8323     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8326     doc.ClearSelection2 True
8327     Set feature = ReferencePlane("YZ", 0.05#)
8328     Remember "4", feature
8329     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8332     doc.ClearSelection2 True
8333     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8335     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8337     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8338     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8340     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8341     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8343     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8345     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8346     Remember "5", feature
8347     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8350     doc.ClearSelection2 True
8351     Set feature = FoldedFlatPattern()
8352     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8358     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8361     doc.ClearSelection2 True
8362     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8363     Set feature = InsertComponent("P01a", "block", transform, True)
8364     Remember "0", feature
8365     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8368     doc.ClearSelection2 True
8369     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8370     Set feature = InsertComponent("P02a", "ring", transform, False)
8371     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
8377     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8378     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8380     doc.ClearSelection2 True
8381     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8382     Set feature = InsertComponent("P01a", "block", transform, True)
8383     Remember "0", feature
8384     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8385     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8387     doc.ClearSelection2 True
8388     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8389     Set feature = InsertComponent("P02a", "ring", transform, False)
8390     Remember "1", feature
8391     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8392     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8394     doc.ClearSelection2 True
8395     Set feature = components("block")
8396     Ground feature, False
8397     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8403     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8404     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8406     doc.ClearSelection2 True
8407     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8408     Set feature = InsertComponent("P01a", "block", transform, True)
8409     Remember "0", feature
8410     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8411     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8413     doc.ClearSelection2 True
8414     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8415     Set feature = InsertComponent("P02a", "ring", transform, False)
8416     Remember "1", feature
8417     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8420     doc.ClearSelection2 True
8421     Set feature = components("ring")
8422     Ground feature, True
8423     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8429     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8432     doc.ClearSelection2 True
8433     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8434     Set feature = InsertComponent("P01a", "block", transform, True)
8435     Remember "0", feature
8436     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8437     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8439     doc.ClearSelection2 True
8440     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8441     Set feature = InsertComponent("P02a", "ring", transform, False)
8442     Remember "1", feature
8443     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8444     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8446     doc.ClearSelection2 True
8447     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8449     feature.Visible = 0
8450     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8456     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8459     doc.ClearSelection2 True
8460     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8461     Set feature = InsertComponent("P01a", "block", transform, True)
8462     Remember "0", feature
8463     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8466     doc.ClearSelection2 True
8467     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8468     Set feature = InsertComponent("P02a", "ring", transform, False)
8469     Remember "1", feature
8470     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8473     doc.ClearSelection2 True
8474     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8476     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8477     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8483     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8486     doc.ClearSelection2 True
8487     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8488     Set feature = InsertComponent("P01a", "block", transform, True)
8489     Remember "0", feature
8490     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8491     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8493     doc.ClearSelection2 True
8494     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8495     Set feature = InsertComponent("P02a", "ring", transform, False)
8496     Remember "1", feature
8497     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8498     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8500     doc.ClearSelection2 True
8501     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8503     doc.ClearSelection2 True
8504     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8505     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8506     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8507     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8513     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8516     doc.ClearSelection2 True
8517     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8518     Set feature = InsertComponent("P01a", "block", transform, True)
8519     Remember "0", feature
8520     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8523     doc.ClearSelection2 True
8524     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8525     Set feature = InsertComponent("P02a", "ring", transform, False)
8526     Remember "1", feature
8527     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8530     doc.ClearSelection2 True
8531     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8533     doc.ClearSelection2 True
8534     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8535     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8536     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8537     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
8543     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8546     doc.ClearSelection2 True
8547     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8548     Set feature = InsertComponent("P01a", "block", transform, True)
8549     Remember "0", feature
8550     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8551     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8553     doc.ClearSelection2 True
8554     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8555     Set feature = InsertComponent("P02a", "ring", transform, False)
8556     Remember "1", feature
8557     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8558     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8560     doc.ClearSelection2 True
8561     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8563     doc.ClearSelection2 True
8564     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8565     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8566     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8567     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8573     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8576     doc.ClearSelection2 True
8577     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8578     Set feature = InsertComponent("P01a", "block", transform, True)
8579     Remember "0", feature
8580     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8583     doc.ClearSelection2 True
8584     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8585     Set feature = InsertComponent("P02a", "ring", transform, False)
8586     Remember "1", feature
8587     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8588     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8590     doc.ClearSelection2 True
8591     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8593     doc.ClearSelection2 True
8594     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8595     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8596     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8597     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8603     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8606     doc.ClearSelection2 True
8607     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8608     Set feature = InsertComponent("P01a", "block", transform, True)
8609     Remember "0", feature
8610     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8613     doc.ClearSelection2 True
8614     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8615     Set feature = InsertComponent("P02a", "ring", transform, False)
8616     Remember "1", feature
8617     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8620     doc.ClearSelection2 True
8621     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8623     doc.ClearSelection2 True
8624     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8625     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8626     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8627     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
8633     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8636     doc.ClearSelection2 True
8637     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8638     Set feature = InsertComponent("P01a", "block", transform, True)
8639     Remember "0", feature
8640     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8641     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8643     doc.ClearSelection2 True
8644     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8645     Set feature = InsertComponent("P02a", "ring", transform, False)
8646     Remember "1", feature
8647     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8650     doc.ClearSelection2 True
8651     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8653     doc.ClearSelection2 True
8654     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8655     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8656     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
8657     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
8663     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8664     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8666     doc.ClearSelection2 True
8667     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8668     Set feature = InsertComponent("P03a", "P03a", transform, True)
8669     Remember "0", feature
8670     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8673     doc.ClearSelection2 True
8674     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8675     Set feature = InsertComponent("P16a", "P16a", transform, False)
8676     Remember "1", feature
8677     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8680     doc.ClearSelection2 True
8681     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8683     doc.ClearSelection2 True
8684     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8685     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8686     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8687     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8689     doc.ClearSelection2 True
8690     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8691     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8692     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8693     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
8699     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8702     doc.ClearSelection2 True
8703     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8704     Set feature = InsertComponent("P03a", "P03a", transform, True)
8705     Remember "0", feature
8706     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8709     doc.ClearSelection2 True
8710     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8711     Set feature = InsertComponent("P16a", "P16a", transform, False)
8712     Remember "1", feature
8713     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8714     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8716     doc.ClearSelection2 True
8717     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8719     doc.ClearSelection2 True
8720     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8721     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8722     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8723     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8725     doc.ClearSelection2 True
8726     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8727     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8728     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8729     Remember "2", feature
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
8741     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8744     doc.ClearSelection2 True
8745     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8746     Set feature = InsertComponent("P01a", "P01a", transform, True)
8747     Remember "0", feature
8748     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8749     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8751     doc.ClearSelection2 True
8752     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8753     Set feature = InsertComponent("P16a", "P16a", transform, False)
8754     Remember "1", feature
8755     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8756     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8758     doc.ClearSelection2 True
8759     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8760     tangentTry = 0
8761     tangentAlign = 1
8762     tangentLog = ""
8763     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8765         doc.ClearSelection2 True
8766         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8767         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8768         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8769         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
8770         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8771         If tangentOk Then Exit Do
8772         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
8773         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8775         doc.EditUndo2 1
8776         tangentAlign = 1 - tangentAlign
8777         tangentTry = tangentTry + 1
    Loop
8779     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8780     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8781     Remember "2", feature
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
8793     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8796     doc.ClearSelection2 True
8797     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8798     Set feature = InsertComponent("P01a", "P01a", transform, True)
8799     Remember "0", feature
8800     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8803     doc.ClearSelection2 True
8804     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8805     Set feature = InsertComponent("P16a", "P16a", transform, False)
8806     Remember "1", feature
8807     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8810     doc.ClearSelection2 True
8811     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8812     tangentTry = 0
8813     tangentAlign = 0
8814     tangentLog = ""
8815     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8817         doc.ClearSelection2 True
8818         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8819         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8820         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8821         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
8822         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8823         If tangentOk Then Exit Do
8824         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
8825         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8827         doc.EditUndo2 1
8828         tangentAlign = 1 - tangentAlign
8829         tangentTry = tangentTry + 1
    Loop
8831     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8832     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8833     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8842     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8845     doc.ClearSelection2 True
8846     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8847     Set feature = InsertComponent("P01a", "block", transform, True)
8848     Remember "0", feature
8849     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8852     doc.ClearSelection2 True
8853     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8854     Set feature = InsertComponent("P02a", "ring", transform, False)
8855     Remember "1", feature
8856     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8857     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8859     doc.ClearSelection2 True
8860     Set axis1 = WorldAxis(1, 0, 0)
8861     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8863     doc.ClearSelection2 True
8864     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8866     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8868     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8870     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8872     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8874     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8876     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8877     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8886     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8889     doc.ClearSelection2 True
8890     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8891     Set feature = InsertComponent("P01a", "block", transform, True)
8892     Remember "0", feature
8893     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8896     doc.ClearSelection2 True
8897     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8898     Set feature = InsertComponent("P02a", "ring", transform, False)
8899     Remember "1", feature
8900     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8901     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8903     doc.ClearSelection2 True
8904     Set axis1 = WorldAxis(1, 0, 0)
8905     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8907     doc.ClearSelection2 True
8908     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8910     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8912     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8914     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8916     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8918     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8920     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8921     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
8927     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8930     doc.ClearSelection2 True
8931     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8932     Set feature = InsertComponent("P01a", "block", transform, True)
8933     Remember "0", feature
8934     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8937     doc.ClearSelection2 True
8938     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8939     Set feature = InsertComponent("P02a", "ring", transform, False)
8940     Remember "1", feature
8941     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8942     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8944     doc.ClearSelection2 True
8945     AddConfigurationState "second", Array("ring"), "master"
8946     Set feature = lastFeature
8947     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
8953     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8956     doc.ClearSelection2 True
8957     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8958     Set feature = InsertComponent("P01a", "block", transform, True)
8959     Remember "0", feature
8960     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8963     doc.ClearSelection2 True
8964     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8965     Set feature = InsertComponent("P02a", "ring", transform, False)
8966     Remember "1", feature
8967     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8970     doc.ClearSelection2 True
8971     AddConfigurationState "second", Array("ring"), "second"
8972     Set feature = lastFeature
8973     Remember "2", feature
End Sub

Private Sub Build93()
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
8993     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8996     doc.ClearSelection2 True
8997     AddDisplayStateState "View1", Array("ring"), "Default"
8998     Set feature = lastFeature
8999     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9005     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9008     doc.ClearSelection2 True
9009     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9010     Set feature = InsertComponent("P01a", "block", transform, True)
9011     Remember "0", feature
9012     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9015     doc.ClearSelection2 True
9016     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9017     Set feature = InsertComponent("P02a", "ring", transform, False)
9018     Remember "1", feature
9019     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9020     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9022     doc.ClearSelection2 True
9023     AddDisplayStateState "View1", Array("ring"), "View1"
9024     Set feature = lastFeature
9025     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9032     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9035     doc.ClearSelection2 True
9036     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9037     Set feature = InsertComponent("P01a", "block", transform, True)
9038     Remember "0", feature
9039     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9042     doc.ClearSelection2 True
9043     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9044     Set feature = InsertComponent("P02a", "ring", transform, False)
9045     Remember "1", feature
9046     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9049     doc.ClearSelection2 True
9050     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9052     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9054     doc.GraphicsRedraw2
9055     Set feature = lastFeature
9056     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9063     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9066     doc.ClearSelection2 True
9067     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9068     Set feature = InsertComponent("P01a", "block", transform, True)
9069     Remember "0", feature
9070     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9071     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9073     doc.ClearSelection2 True
9074     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9075     Set feature = InsertComponent("P02a", "ring", transform, False)
9076     Remember "1", feature
9077     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9080     doc.ClearSelection2 True
9081     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9083     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9085     doc.GraphicsRedraw2
9086     Set feature = lastFeature
9087     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9094     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9097     doc.ClearSelection2 True
9098     StartSketch "XZ", Nothing, 0.0#
9099     p = LocalPoint(0.0#, 0.0#, 0.0#)
9100     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9101     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9103     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9104     EndEntity
9105     Require segment, "Sketch entity creation failed"
9106     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9108     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9110     doc.SketchManager.InsertSketch True
9111     Set feature = NewestFeature()
9112     Remember "axis_circle", feature
9113     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9116     doc.ClearSelection2 True
9117     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9118     Remember "curve", feature
9119     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9122     doc.ClearSelection2 True
9123     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9124     Remember "profile_plane", feature
9125     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9128     doc.ClearSelection2 True
9129     StartSketchOnFeature Ref("profile_plane")
9130     p = LocalPoint(0.01#, 0.0#, 0.0#)
9131     ProfileCentre p
9132     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9133     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9135     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9136     EndEntity
9137     Require segment, "Sketch entity creation failed"
9138     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9139     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9141     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9143     doc.SketchManager.InsertSketch True
9144     Set feature = NewestFeature()
9145     Remember "profile", feature
9146     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9149     doc.ClearSelection2 True
9150     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9152     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9153     Set feature = Ref("curve")
9154     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9156     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9157     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9164     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9167     doc.ClearSelection2 True
9168     StartSketch "XZ", Nothing, 0.0#
9169     p = LocalPoint(0.0#, 0.0#, 0.0#)
9170     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9171     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9173     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9174     EndEntity
9175     Require segment, "Sketch entity creation failed"
9176     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9178     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9180     doc.SketchManager.InsertSketch True
9181     Set feature = NewestFeature()
9182     Remember "axis_circle", feature
9183     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9184     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9186     doc.ClearSelection2 True
9187     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9188     Remember "curve", feature
9189     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9192     doc.ClearSelection2 True
9193     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9194     Remember "profile_plane", feature
9195     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9198     doc.ClearSelection2 True
9199     StartSketchOnFeature Ref("profile_plane")
9200     p = LocalPoint(0.01#, 0.0#, 0.0#)
9201     ProfileCentre p
9202     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9203     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9205     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9206     EndEntity
9207     Require segment, "Sketch entity creation failed"
9208     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9209     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9211     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9213     doc.SketchManager.InsertSketch True
9214     Set feature = NewestFeature()
9215     Remember "profile", feature
9216     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9219     doc.ClearSelection2 True
9220     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9222     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9223     Set feature = Ref("curve")
9224     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9226     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9227     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9234     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9237     doc.ClearSelection2 True
9238     StartSketch "XZ", Nothing, 0.0#
9239     p = LocalPoint(0.0#, 0.0#, 0.0#)
9240     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9241     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9243     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9244     EndEntity
9245     Require segment, "Sketch entity creation failed"
9246     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9248     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9250     doc.SketchManager.InsertSketch True
9251     Set feature = NewestFeature()
9252     Remember "axis_circle", feature
9253     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9256     doc.ClearSelection2 True
9257     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9258     Remember "curve", feature
9259     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9260     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9262     doc.ClearSelection2 True
9263     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9264     Remember "profile_plane", feature
9265     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9266     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9268     doc.ClearSelection2 True
9269     StartSketchOnFeature Ref("profile_plane")
9270     p = LocalPoint(0.01#, 0.0#, 0.0#)
9271     ProfileCentre p
9272     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9273     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9275     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9276     EndEntity
9277     Require segment, "Sketch entity creation failed"
9278     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9279     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9281     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9283     doc.SketchManager.InsertSketch True
9284     Set feature = NewestFeature()
9285     Remember "profile", feature
9286     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9289     doc.ClearSelection2 True
9290     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9292     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9293     Set feature = Ref("curve")
9294     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9296     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9297     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9304     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9307     doc.ClearSelection2 True
9308     StartSketch "XZ", Nothing, 0.0#
9309     p = LocalPoint(0.0#, 0.0#, 0.0#)
9310     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9311     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9313     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9314     EndEntity
9315     Require segment, "Sketch entity creation failed"
9316     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9318     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9320     doc.SketchManager.InsertSketch True
9321     Set feature = NewestFeature()
9322     Remember "axis_circle", feature
9323     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9326     doc.ClearSelection2 True
9327     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9328     Remember "curve", feature
9329     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9332     doc.ClearSelection2 True
9333     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9334     Remember "profile_plane", feature
9335     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9338     doc.ClearSelection2 True
9339     StartSketchOnFeature Ref("profile_plane")
9340     p = LocalPoint(0.01#, 0.0#, 0.0#)
9341     ProfileCentre p
9342     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9343     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9345     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9346     EndEntity
9347     Require segment, "Sketch entity creation failed"
9348     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9349     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9351     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9353     doc.SketchManager.InsertSketch True
9354     Set feature = NewestFeature()
9355     Remember "profile", feature
9356     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9359     doc.ClearSelection2 True
9360     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9362     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9363     Set feature = Ref("curve")
9364     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9366     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9367     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9374     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9377     doc.ClearSelection2 True
9378     StartSketch "XZ", Nothing, 0.0#
9379     p = LocalPoint(0.0#, 0.0#, 0.0#)
9380     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9381     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9383     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9384     EndEntity
9385     Require segment, "Sketch entity creation failed"
9386     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9388     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9390     doc.SketchManager.InsertSketch True
9391     Set feature = NewestFeature()
9392     Remember "axis_circle", feature
9393     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9396     doc.ClearSelection2 True
9397     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9398     Remember "curve", feature
9399     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9400     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9402     doc.ClearSelection2 True
9403     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9404     Remember "profile_plane", feature
9405     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9408     doc.ClearSelection2 True
9409     StartSketchOnFeature Ref("profile_plane")
9410     p = LocalPoint(0.01#, 0.0#, 0.0#)
9411     ProfileCentre p
9412     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9413     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9415     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9416     EndEntity
9417     Require segment, "Sketch entity creation failed"
9418     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9419     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9421     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9423     doc.SketchManager.InsertSketch True
9424     Set feature = NewestFeature()
9425     Remember "profile", feature
9426     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9429     doc.ClearSelection2 True
9430     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9432     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9433     Set feature = Ref("curve")
9434     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9436     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9437     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9444     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9447     doc.ClearSelection2 True
9448     StartSketch "XZ", Nothing, 0.0#
9449     p = LocalPoint(0.0#, 0.0#, 0.0#)
9450     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9451     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9453     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9454     EndEntity
9455     Require segment, "Sketch entity creation failed"
9456     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9458     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9460     doc.SketchManager.InsertSketch True
9461     Set feature = NewestFeature()
9462     Remember "axis_circle", feature
9463     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9464     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9466     doc.ClearSelection2 True
9467     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9468     Remember "curve", feature
9469     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9472     doc.ClearSelection2 True
9473     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9474     Remember "profile_plane", feature
9475     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9476     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9478     doc.ClearSelection2 True
9479     StartSketchOnFeature Ref("profile_plane")
9480     p = LocalPoint(0.01#, 0.0#, 0.0#)
9481     ProfileCentre p
9482     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9483     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9485     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9486     EndEntity
9487     Require segment, "Sketch entity creation failed"
9488     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9489     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9491     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9493     doc.SketchManager.InsertSketch True
9494     Set feature = NewestFeature()
9495     Remember "profile", feature
9496     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9499     doc.ClearSelection2 True
9500     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9502     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9503     Set feature = Ref("curve")
9504     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9506     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9507     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9514     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9517     doc.ClearSelection2 True
9518     StartSketch "XZ", Nothing, 0.0#
9519     p = LocalPoint(0.0#, 0.0#, 0.0#)
9520     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9521     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9523     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9524     EndEntity
9525     Require segment, "Sketch entity creation failed"
9526     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9528     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9530     doc.SketchManager.InsertSketch True
9531     Set feature = NewestFeature()
9532     Remember "axis_circle", feature
9533     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
9534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9536     doc.ClearSelection2 True
9537     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9538     Remember "curve", feature
9539     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9542     doc.ClearSelection2 True
9543     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9544     Remember "profile_plane", feature
9545     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9548     doc.ClearSelection2 True
9549     StartSketchOnFeature Ref("profile_plane")
9550     p = LocalPoint(0.01#, 0.0#, 0.0#)
9551     ProfileCentre p
9552     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9553     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9555     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9556     EndEntity
9557     Require segment, "Sketch entity creation failed"
9558     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9559     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9561     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9563     doc.SketchManager.InsertSketch True
9564     Set feature = NewestFeature()
9565     Remember "profile", feature
9566     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9569     doc.ClearSelection2 True
9570     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9572     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9573     Set feature = Ref("curve")
9574     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9576     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9577     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9584     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9587     doc.ClearSelection2 True
9588     StartSketch "XZ", Nothing, 0.0#
9589     p = LocalPoint(0.0#, 0.0#, 0.0#)
9590     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9591     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9593     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9594     EndEntity
9595     Require segment, "Sketch entity creation failed"
9596     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9598     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9600     doc.SketchManager.InsertSketch True
9601     Set feature = NewestFeature()
9602     Remember "axis_circle", feature
9603     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9606     doc.ClearSelection2 True
9607     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
9608     Remember "curve", feature
9609     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9612     doc.ClearSelection2 True
9613     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9614     Remember "profile_plane", feature
9615     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9616     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9618     doc.ClearSelection2 True
9619     StartSketchOnFeature Ref("profile_plane")
9620     p = LocalPoint(0.01#, 0.0#, 0.0#)
9621     ProfileCentre p
9622     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9623     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9625     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9626     EndEntity
9627     Require segment, "Sketch entity creation failed"
9628     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9629     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9631     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9633     doc.SketchManager.InsertSketch True
9634     Set feature = NewestFeature()
9635     Remember "profile", feature
9636     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9639     doc.ClearSelection2 True
9640     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9642     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9643     Set feature = Ref("curve")
9644     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9646     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9647     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9656     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9657     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9659     doc.ClearSelection2 True
9660     StartSketch "XZ", Nothing, 0.0#
9661     p = LocalPoint(0.0#, 0.0#, 0.0#)
9662     q = LocalPoint(0.04#, 0.0#, 0.0#)
9663     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9664     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9666     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9667     EndEntity
9668     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9670     segment.ConstructionGeometry = False
9671     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9672     p = LocalPoint(0.04#, 0.0#, 0.0#)
9673     q = LocalPoint(0.04#, 0.0#, 0.005#)
9674     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9675     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9677     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9678     EndEntity
9679     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9681     segment.ConstructionGeometry = False
9682     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9683     p = LocalPoint(0.04#, 0.0#, 0.005#)
9684     q = LocalPoint(0.005#, 0.0#, 0.005#)
9685     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9686     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9688     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9689     EndEntity
9690     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9692     segment.ConstructionGeometry = False
9693     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9694     p = LocalPoint(0.005#, 0.0#, 0.005#)
9695     q = LocalPoint(0.005#, 0.0#, 0.03#)
9696     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9697     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9699     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9700     EndEntity
9701     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9703     segment.ConstructionGeometry = False
9704     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9705     p = LocalPoint(0.005#, 0.0#, 0.03#)
9706     q = LocalPoint(0.0#, 0.0#, 0.03#)
9707     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9708     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9710     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9711     EndEntity
9712     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9714     segment.ConstructionGeometry = False
9715     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9716     p = LocalPoint(0.0#, 0.0#, 0.03#)
9717     q = LocalPoint(0.0#, 0.0#, 0.0#)
9718     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9719     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9721     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9722     EndEntity
9723     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9725     segment.ConstructionGeometry = False
9726     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9728     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9730     doc.SketchManager.InsertSketch True
9731     Set feature = NewestFeature()
9732     Remember "0", feature
9733     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9736     doc.ClearSelection2 True
9737     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9739     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9741     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9742     Remember "1", feature
9743     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9746     doc.ClearSelection2 True
9747     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
9748     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9750     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9751     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
9756     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
9757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9759     doc.ClearSelection2 True
9760     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
9761     Set feature = doc
9762     Remember "0", feature
End Sub
