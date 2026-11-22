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
222     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
223     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
224     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
227     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
228     On Error Resume Next
229     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
230     Resume Cleanup
Cleanup:
232     On Error Resume Next
233     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
235     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
236     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
237     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
239     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
240     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
241     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
243     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
244     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
245     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
247     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
248     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
249     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
251     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
252     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
253     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
263     On Error GoTo Failed
264     Set doc = Nothing
265     Set loadedDocs = Nothing
266     started = Timer
267     identity = DesignId(index)
268     currentIdentity = identity
269     Set mitigations = CreateObject("Scripting.Dictionary")
270     Set primaryFailures = CreateObject("Scripting.Dictionary")
271     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
272     matrixLogged = False
273     drivenCount = 0
274     Set widthDimension = Nothing
275     apiInputs = "": callInputs = ""
276     stepLabel = identity & ": preflight"
277     status = "failed"
278     files = "[]"
279     currentFolder = folder
280     message = Unsupported(index)
281     If Len(message) = 0 Then message = MissingDependency(index, folder)
282     If Len(message) = 0 Then message = VersionGate(index, major)
283     If major < 26 Then message = "needs SolidWorks 2018+"
284     If Len(message) > 0 Then
285         status = "not_scripted"
286         GoTo Finished
    End If
288     Set refs = CreateObject("Scripting.Dictionary")
289     Set components = CreateObject("Scripting.Dictionary")
290     Set stateChecks = New Collection
291     Set loadedDocs = New Collection
292     Set lastFeature = Nothing
293     If IsDrawing(index) Then
294         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
296         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
298         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
299         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
300         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
302         loadedDocs.Add model.GetTitle()
    Else
304         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
307     Set doc = app.NewDocument(template, 0, 0#, 0#)
308     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
310     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
312     oldFeatureErrors = doc.ShowFeatureErrorDialog
313     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
315     doc.ShowFeatureErrorDialog = False
316     BuildDesign index
317     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
319         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
321     VerifyEquations
322     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
323     Set fs = CreateObject("Scripting.FileSystemObject")
324     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
325     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
326     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
328     SaveFile fs.BuildPath(folder, native)
329     If IsDrawing(index) Then
330         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
332         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
334         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
336         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
339     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
341         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
343         app.CloseDoc doc.GetTitle()
344         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
346         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
348     status = "ok"
349     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
350     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
353     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
354     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
355     status = "failed"
356     files = "[]"
357     Resume Finished
Finished:
359     On Error GoTo ReportFailed
360     priorRows = resultRows
361     If Len(priorRows) > 0 Then priorRows = priorRows & ","
362     GoSub PersistRow
363     On Error GoTo CleanupFailed
364     EndEntity
365     If status <> "ok" Then
366         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
368         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
370         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
372         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
374         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
376         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
378     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
380         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
382         app.CloseDoc doc.GetTitle()
    End If
384     Set doc = Nothing
385     If Not loadedDocs Is Nothing Then
386         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
388             app.CloseDoc CStr(title)
        Next title
    End If
391     Set loadedDocs = Nothing
392     On Error GoTo ReportFailed
393     GoSub PersistRow
394     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
395     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
398     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
399     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
400     status = "failed"
401     files = "[]"
402     GoSub PersistRow
403     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
406     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
408     elapsed = Timer - started
409     If elapsed < 0 Then elapsed = elapsed + 86400#
410     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
414     resultRows = priorRows & resultRow
415     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
416     Return
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim stream As Object
421     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
423     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
425     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
427     stream.Open
    stepLabel = currentIdentity & ": LoadFromFile"
429     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadText"
431     ReadUtf8 = stream.ReadText
    stepLabel = currentIdentity & ": Close"
433     stream.Close
End Function

Private Function JsonRowValue(ByVal row As String, ByVal key As String) As String
    ' The string value of a top-level key of one results.json row (rows are written by this builder).
    Dim i As Long, depth As Long, c As String, token As String, j As Long, isKey As Boolean
439     i = 1
440     Do While i <= Len(row)
441         c = Mid$(row, i, 1)
442         If c = "{" Then
443             depth = depth + 1
        ElseIf c = "}" Then
445             depth = depth - 1
        ElseIf c = Chr$(34) Then
447             token = ""
448             i = i + 1
449             Do While i <= Len(row)
450                 c = Mid$(row, i, 1)
451                 If c = "\" Then
452                     i = i + 1
453                     token = token & Mid$(row, i, 1)
                ElseIf c = Chr$(34) Then
455                     Exit Do
                Else
457                     token = token & c
                End If
459                 i = i + 1
            Loop
461             j = i + 1
462             Do While j <= Len(row) And Mid$(row, j, 1) = " "
463                 j = j + 1
            Loop
465             isKey = (depth = 1 And Mid$(row, j, 1) = ":")
466             If isKey And token = key Then
467                 j = j + 1
468                 Do While j <= Len(row) And Mid$(row, j, 1) = " "
469                     j = j + 1
                Loop
471                 If Mid$(row, j, 1) = Chr$(34) Then
472                     j = j + 1
473                     Do While j <= Len(row)
474                         c = Mid$(row, j, 1)
475                         If c = "\" Then
476                             j = j + 1
477                             JsonRowValue = JsonRowValue & Mid$(row, j, 1)
                        ElseIf c = Chr$(34) Then
479                             Exit Do
                        Else
481                             JsonRowValue = JsonRowValue & c
                        End If
483                         j = j + 1
                    Loop
                End If
486                 Exit Function
            End If
        End If
489         i = i + 1
    Loop
End Function

Private Sub FindBuilt(ByVal parent As String, ByVal ownName As String, ByVal version As String, ByVal build As String)
    ' Recipes that were ok on this exact SolidWorks version and build in a sibling output folder.
    Dim fs As Object, sub1 As Object, text As String, i As Long, depth As Long, start As Long
    Dim inString As Boolean, c As String, row As String, identity As String
497     Set fs = CreateObject("Scripting.FileSystemObject")
498     On Error Resume Next
    stepLabel = currentIdentity & ": GetFolder"
500     For Each sub1 In fs.GetFolder(parent).SubFolders
    stepLabel = currentIdentity & ": Name"
502         If InStr(1, sub1.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 And sub1.Name <> ownName Then
    stepLabel = currentIdentity & ": FileExists"
504             If fs.FileExists(fs.BuildPath(sub1.Path, "results.json")) Then
505                 text = ""
    stepLabel = currentIdentity & ": BuildPath"
507                 text = ReadUtf8(fs.BuildPath(sub1.Path, "results.json"))
508                 depth = 0: inString = False
509                 For i = 1 To Len(text)
510                     c = Mid$(text, i, 1)
511                     If inString Then
512                         If c = "\" Then
513                             i = i + 1
                        ElseIf c = Chr$(34) Then
515                             inString = False
                        End If
                    ElseIf c = Chr$(34) Then
518                         inString = True
                    ElseIf c = "{" Then
520                         depth = depth + 1
521                         If depth = 1 Then start = i
                    ElseIf c = "}" Then
523                         depth = depth - 1
524                         If depth = 0 Then
525                             row = Mid$(text, start, i - start + 1)
526                             identity = JsonRowValue(row, "id")
    stepLabel = currentIdentity & ": Name"
528                             If Len(identity) > 0 And JsonRowValue(row, "status") = "ok" And JsonRowValue(row, "build") = build And JsonRowValue(row, "version") = version Then skipBuilt(identity) = sub1.Name
                        End If
                    End If
                Next i
            End If
        End If
    Next sub1
535     On Error GoTo 0
End Sub

Private Sub ResolveSkips(ByVal folder As String)
    ' A skipped part that a recipe which runs needs is rebuilt in this run (its row is an ordinary ok row).
    Dim i As Long, k As Long, changed As Boolean, parts As Variant, found As Long, rebuilt As String, dependency As String
541     For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
543         If skipBuilt.Exists(DesignId(i)) Then found = found + 1
    Next i
545     If found = 0 Then
546         AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (no previous results found; building everything)"
547         Exit Sub
    End If
549     Do
550         changed = False
551         For i = 0 To 107 - 1
    stepLabel = currentIdentity & ": Exists"
553             If Not skipBuilt.Exists(DesignId(i)) And Len(DependencyIds(i)) > 0 Then
554                 parts = Split(DependencyIds(i), ",")
555                 For k = 0 To UBound(parts)
556                     dependency = CStr(parts(k))
    stepLabel = currentIdentity & ": Exists"
558                     If skipBuilt.Exists(dependency) Then
    stepLabel = currentIdentity & ": Remove"
560                         skipBuilt.Remove dependency
561                         rebuilt = rebuilt & " " & dependency
562                         found = found - 1
563                         changed = True
                    End If
                Next k
            End If
        Next i
    Loop While changed
569     AppendLog folder, "setup", "run mode", 0, 0, "run mode: left (" & CStr(found) & " skipped as already built on " & BuildLabel() & ")"
570     If Len(rebuilt) > 0 Then AppendLog folder, "setup", "run mode", 0, 0, "rebuilt because a recipe in this run needs them:" & rebuilt
End Sub

Private Function BuildLabel() As String
574     BuildLabel = runBuild
End Function

Private Sub RecordSkipped(ByVal identity As String, ByVal builtIn As String, ByVal folder As String, ByVal version As String, ByVal build As String)
    Dim row As String
579     currentIdentity = identity
580     row = "{""id"":" & Quote(identity) & ",""status"":""skipped_built"",""error"":"""",""built_in"":" & Quote(builtIn) & _
        ",""files"":[],""app"":""SolidWorks"",""version"":" & Quote(version) & ",""build"":" & Quote(build) & ",""mitigations"":{},""seconds"":0}"
582     If Len(resultRows) > 0 Then resultRows = resultRows & ","
583     resultRows = resultRows & row
584     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
585     AppendLog folder, identity, "skipped", 0, 0, "built in " & builtIn
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
590     needle = """status"":" & Quote(status) & ",""error"""
591     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
597     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
598     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
603     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
605     TryTopologySelect = topology.Select4(appendSelection, data)
606     Exit Function
Failed:
608     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
613     If swMajor < 34 And Not always Then Exit Sub
614     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
615     mitigations(itemName) = mitigations(itemName) + 1
616     If primaryFailed Then
617         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
618         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
619         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
625     For Each itemName In mitigations.Keys
626         If Len(entries) > 0 Then entries = entries & " "
627         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
628         If primaryFailures.Exists(itemName) Then
629             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
632     If Len(entries) = 0 Then entries = "none"
633     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
638     For Each itemName In mitigations.Keys
639         If Len(entries) > 0 Then entries = entries & ","
640         counts = "{""count"":" & CStr(mitigations(itemName))
641         If primaryFailures.Exists(itemName) Then
642             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
644         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
646     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
651     channel = FreeFile
652     Open folder & "\FixtureBuilder.log" For Append As #channel
653     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
656     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
661     Set fs = CreateObject("Scripting.FileSystemObject")
662     If Len(tried) > 0 Then tried = tried & "; "
663     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
665     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
672     Set fs = CreateObject("Scripting.FileSystemObject")
673     Select Case kind
        Case "part"
675             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
677             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
679             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
681     If Len(override) > 0 Then
682         candidate = TryTemplate(override, tried)
683         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
686     defaultTemplate = app.GetUserPreferenceStringValue(preference)
687     If Len(defaultTemplate) > 0 Then
688         candidate = TryTemplate(defaultTemplate, tried)
689         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
692     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
694     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
696     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
698     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
700     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
702     extension = fs.GetExtensionName(filename)
703     For Each folder In Split(folders, ";")
704         folder = Trim$(CStr(folder))
705         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
707             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
708             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
710             match = fs.BuildPath(folder, "*." & extension)
711             If Len(tried) > 0 Then tried = tried & "; "
712             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
714             If fs.FolderExists(folder) Then
715                 match = Dir$(match)
716                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
718                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
719                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
720                     match = Dir$()
                Loop
            End If
        End If
    Next folder
725     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
729     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
735     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
736     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
742     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
744     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
746     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
748     Set manager = doc.Extension.CustomPropertyManager("")
749     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
751         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
753         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
756     configs = doc.GetConfigurationNames()
757     If Not IsEmpty(configs) Then
758         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
760             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
761             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
763                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
765                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
773     text = Replace(text, "\", "\\")
774     text = Replace(text, Chr$(34), "\" & Chr$(34))
775     text = Replace(text, vbCr, "\r")
776     text = Replace(text, vbLf, "\n")
777     text = Replace(text, vbTab, "\t")
778     For code = 0 To 31
779         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
781     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
786     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
787     Set regex = CreateObject("VBScript.RegExp")
788     regex.Global = True
789     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
790     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
795     Set stream = CreateObject("ADODB.Stream")
796     stream.Type = 2
797     stream.Charset = "utf-8"
798     stream.Open
799     stream.WriteText text
800     stream.Position = 0
801     stream.Type = 1
802     stream.Position = 3
803     Set binaryStream = CreateObject("ADODB.Stream")
804     binaryStream.Type = 1
805     binaryStream.Open
806     stream.CopyTo binaryStream
807     binaryStream.SaveToFile path, 2
808     binaryStream.Close
809     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
813     If itemName = "last" Then
814         Set Ref = lastFeature
    Else
816         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
821     Require feature, "Feature API returned no feature"
822     Set lastFeature = feature
823     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
825     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
829     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
833     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
839     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
841     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
843     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
846     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
848     If TypeOf entity Is SldWorks.SketchSegment Then
849         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
851         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
853         Set topology = entity
854         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
858             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
859             selected = TryTopologySelect(topology, appendSelection, data)
860             afterSelect = before
861             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
863                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
864                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
865                 If Select4Grew(appendSelection, before, afterSelect) Then
866                     RecordMitigation "select4-false-but-selected", True
867                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
868                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
873             selected = topology.Select4(appendSelection, data)
        End If
875         If Not selected Then
876             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
877             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
879             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
880                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
882             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
890     If appendSelection Then
891         Select4Grew = (after = before + 1)
    Else
893         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
902     If Not appendSelection Then Exit Function
903     RecordMitigation "multiselect2-append-count", True
904     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
905     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
906     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
907     If after <> before + 1 Then Exit Function
908     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
909     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
915     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
916     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
917     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
918     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
925     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
927     bodies = PartDocument(doc).GetBodies2(0, False)
928     If Not IsEmpty(bodies) Then
929         For Each body In bodies
930             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
932                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
935                 entities = body.GetEdges()
            End If
937             If Not IsEmpty(entities) Then
938                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
940                     closeFlag = entity.GetClosestPointOn(x, y, z)
941                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
942                     matches = False
943                     If distance <= 0.0000001 ^ 2 Then
944                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
946                             normal = entity.Normal
947                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
950                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
952                             tangent = curve.Evaluate2(closeFlag(3), 1)
953                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
954                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
957                     If matches Then
958                         count = count + 1
959                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
965     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
971     doc.ClearSelection2 True
972     If Not face Is Nothing Then
973         sketchPlane = "face"
974         Pick face, False, 0
    Else
976         sketchPlane = plane
977         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
979         Set feature = doc.FirstFeature()
980         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
982             If feature.GetTypeName2() = "RefPlane" Then
983                 If count = wanted Then Exit Do
984                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
987             Set feature = feature.GetNextFeature()
        Loop
989         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
991         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
992         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
994             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
995             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
997             doc.ClearSelection2 True
998             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1000             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1004     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1006     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
1011     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
1013     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
1014     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
1015     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
1017     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
1019     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
1020     Require active, "Assembly activation failed"
1021     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
1023     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
1024     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
1026     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
1027     Set components(itemName) = component
1028     Ground component, grounded
1029     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
1034     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1036     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
1037     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
1039         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
1042         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1048     Set assemblyDoc = doc
1049     On Error GoTo Failed
1050     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1052     Set doc = component.GetModelDoc2()
1053     Require doc, "Component model is not loaded"
1054     Set entity = Geom(kind, x, y, z, nx, ny, nz)
1055     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1057     Set ComponentGeom = component.GetCorrespondingEntity(entity)
1058     Require ComponentGeom, "Component entity mapping failed"
1059     Exit Function
Failed:
1061     message = "(line " & CStr(Erl) & "): " & Err.Description
1062     Set doc = assemblyDoc
1063     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
1069     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1070     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
1074         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1076         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
1077         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1078         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
1079         upper = 0#
1080         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
1082         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
1083         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
1086     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
1087     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
1097     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
1099     bodies = PartDocument(doc).GetBodies2(0, False)
1100     If Not IsEmpty(bodies) Then
1101         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
1103             entities = body.GetFaces()
1104             If Not IsEmpty(entities) Then
1105                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
1107                     closeFlag = entity.GetClosestPointOn(x, y, z)
1108                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
1110                         Set surface = entity.GetSurface()
1111                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
1113                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
1115                                 params = surface.CylinderParams
1116                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
1117                                 If length > 0 Then
1118                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
1119                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
1120                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
1121                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
1122                                     If size > 0.000000001 Then
1123                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
1124                                             count = count + 1
1125                                             Set CylinderFace = entity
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
1136     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
1141     Set assemblyDoc = doc
1142     On Error GoTo Failed
1143     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
1145     Set doc = component.GetModelDoc2()
1146     Require doc, "Component model is not loaded"
1147     Set entity = CylinderFace(x, y, z, nx, ny, nz)
1148     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
1150     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
1151     Require ComponentCylinderGeom, "Component entity mapping failed"
1152     Exit Function
Failed:
1154     message = "(line " & CStr(Erl) & "): " & Err.Description
1155     Set doc = assemblyDoc
1156     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
1165     box = component.GetBox(False, False)
1166     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
1167     If nx <> 0 Then
1168         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
1170         index = 1: sign = ny: plane = py
    Else
1172         index = 2: sign = nz: plane = pz
    End If
1174     a = sign * (box(index) - plane)
1175     b = sign * (box(index + 3) - plane)
1176     low = a: high = b
1177     If b < a Then
1178         low = b: high = a
    End If
1180     centre = (low + high) / 2
1181     If wantOutside Then
1182         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
1184         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
1186     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
1193     Set surface = entity.GetSurface()
1194     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
1196     params = surface.CylinderParams
1197     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
1198     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1203     For Each item In values
1204         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1210     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1212     For Each key In components.Keys
1213         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1215         map(CStr(key)) = CStr(component.Name2)
    Next key
1217     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1228     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1229         RecordMitigation "showconfiguration-already-active", False, True
1230         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1233     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1235     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1236     If nowActive = configName Then
1237         If Not shown Then
1238             RecordMitigation "showconfiguration-false-but-active", True, True
1239             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1241         Exit Sub
    End If
1243     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1252     Set configManager = doc.ConfigurationManager
1253     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1255     existing = doc.GetConfigurationNames()
1256     If Not IsEmpty(existing) Then
1257         For Each item In existing
1258             If Len(names) > 0 Then names = names & ", "
1259             names = names & CStr(item)
1260             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1264     Set config = configManager.ActiveConfiguration
1265     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1267     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1270     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1271     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1273     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1275     If config.Name <> configName Then
1276         RecordMitigation "configuration-activate-after-add", True, True
1277         ActivateConfiguration doc, configName, "the new configuration"
1278         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1280     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1283         instance = CStr(components(CStr(item)).Name2)
1284         statuses = ""
1285         For attempt = 0 To 1
1286             If attempt = 1 Then
1287                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1289                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1292             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1294             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1295             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1296             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1298             status = component.SetSuppression2(0)
1299             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1300             If status = swSuppressionChangeOk Then
1301                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1302                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1303                 Exit For
            End If
        Next attempt
1306         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1308     wanted = master
1309     If requestedActive <> "master" Then wanted = configName
1310     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1312     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1314     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1315     Set entry = CreateObject("Scripting.Dictionary")
1316     entry("kind") = "configuration"
1317     entry("master") = master
1318     entry("name") = configName
1319     entry("active") = wanted
1320     entry("targets") = targets
1321     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1323     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1331     Set configManager = doc.ConfigurationManager
1332     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1334     Set config = configManager.ActiveConfiguration
1335     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1337     states = config.GetDisplayStates()
1338     If Not IsEmpty(states) Then
1339         For Each item In states
1340             If Len(names) > 0 Then names = names & ", "
1341             names = names & CStr(item)
1342             defaultState = CStr(item)
1343             count = count + 1
        Next item
    End If
1346     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1347     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1349     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1351     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1352     For Each item In targets
1353         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1355         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1357         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1359             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1361             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1363             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1364             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1367     wanted = defaultState
1368     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1370     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1371     Set entry = CreateObject("Scripting.Dictionary")
1372     entry("kind") = "display_state"
1373     entry("default") = defaultState
1374     entry("name") = stateName
1375     entry("active") = wanted
1376     entry("targets") = targets
1377     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1379     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1384     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1386     everyComponent = AssemblyDocument(model).GetComponents(True)
1387     If Not IsEmpty(everyComponent) Then
1388         For Each item In everyComponent
1389             Set component = item
    stepLabel = currentIdentity & ": Name2"
1391             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1394     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1402     existing = model.GetConfigurationNames()
1403     For Each item In existing
1404         If Len(names) > 0 Then names = names & ", "
1405         names = names & CStr(item)
1406         count = count + 1
1407         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1409     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1411     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1413     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1415     active = config.Name
1416     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1417     Set instanceMap = entry("components")
1418     For Each item In existing
1419         ActivateConfiguration model, CStr(item), "saved configuration"
1420         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1422         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1424             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1425             Set component = parts(CStr(instanceMap(label)))
1426             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1428             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1431     ActivateConfiguration model, active, "saved configuration (reactivating)"
1432     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1437     Set parts = SavedComponents(model)
1438     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1440     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1442         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1443         Set component = parts(CStr(instanceMap(label)))
1444         expected = swComponentVisible
1445         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1447         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1455     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1457     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1459     states = config.GetDisplayStates()
1460     For Each item In states
1461         If Len(names) > 0 Then names = names & ", "
1462         names = names & CStr(item)
1463         count = count + 1
1464         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1466     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1468     CheckVisibility model, entry, CStr(entry("active"))
1469     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1471         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1472         CheckVisibility model, entry, CStr(item)
    Next item
1474     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1481     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1482     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1483     Require model, "The saved assembly could not be reopened to read its states back"
1484     On Error GoTo Failed
1485     For Each entry In stateChecks
1486         If Len(report) > 0 Then report = report & "; "
1487         If CStr(entry("kind")) = "configuration" Then
1488             report = report & ReadBackConfiguration(model, entry)
        Else
1490             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1494     app.CloseDoc model.GetTitle()
1495     CheckSavedStates = "saved file read back: " & report
1496     Exit Function
Failed:
1498     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1500     app.CloseDoc model.GetTitle()
1501     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1506     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1508     Set feature = doc.FirstFeature()
1509     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1511         If feature.GetTypeName2() = "RefPlane" Then
1512             If count = wanted Then Exit Do
1513             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1516         Set feature = feature.GetNextFeature()
    Loop
1518     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1520     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1522     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1523     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1525         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1526         Require feature, "Reference plane failed"
1527         Set feature = NewestFeature()
    End If
1529     Require feature, "Reference plane failed"
1530     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1536     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1538     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1540     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1541     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1543     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1545     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1547     doc.ClearSelection2 True
1548     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1550     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1551     Set WorldAxis = NewestFeature()
1552     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1558     Set vertex = edge.GetStartVertex()
1559     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1561     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1563     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1564     For i = 0 To 1
1565         Set vertex = vertices(i)
1566         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1568         point = vertex.GetPoint()
1569         If PointDistance(point, startPoint) <= 0.0000001 Then
1570             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1572             radii(i) = endRadius
        Else
1574             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1577     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1578     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1582     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1588     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1589     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1591     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1596     ReDim result(LBound(values) To UBound(values))
1597     For i = LBound(values) To UBound(values)
1598         result(i) = CDbl(values(i))
    Next i
1600     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1605     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1607     Set point = app.GetMathUtility().CreatePoint(coordinates)
1608     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1610     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1612     Set point = point.MultiplyTransform(sketchTransform)
1613     Require point, "Math point transform failed"
1614     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1617         values = point.ArrayData
1618         RecordMitigation "arraydata-copy-always"
1619         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1620             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1622             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1626         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1637     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1638     matrix = TransformValues(sketchTransform)
1639     If Not MatrixUsable(matrix) Then Exit Function
1640     localValues = MatrixPoint(matrix, x, y, z)
1641     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1642     RecordMitigation "localpoint-arraydata-mismatch"
1643     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1646     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1655     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1656     If planar Then
1657         mapped = PlaneMap(x, y, z)
1658         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1659             RecoverLocalPoint = mapped
1660             Exit Function
        End If
    End If
1663     RecordMitigation "localpoint-zero-detected"
1664     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1665     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1666     If Not matrixLogged Then
1667         If IsArray(matrix) Then
1668             note = note & " matrix=" & NumberList(matrix)
        Else
1670             note = note & " matrix=unavailable"
        End If
1672         matrixLogged = True
    End If
1674     If MatrixUsable(matrix) Then
1675         localValues = MatrixPoint(matrix, x, y, z)
1676         If planar Then
1677             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1678                 RecordMitigation "localpoint-matrix-mismatch"
1679                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1680                 localValues = Empty
            End If
        End If
1683         If IsArray(localValues) Then
1684             RecordMitigation "localpoint-matrix"
1685             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1686             RecoverLocalPoint = localValues
1687             Exit Function
        End If
    End If
1690     If planar Then
1691         RecordMitigation "localpoint-planemap"
1692         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1693         RecoverLocalPoint = mapped
1694         Exit Function
    End If
1696     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1697     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1703     On Error GoTo Failed
1704     TransformValues = sketchTransform.ArrayData
1705     Exit Function
Failed:
1707     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1713     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1723     If Not IsArray(matrix) Then Exit Function
1724     first = LBound(matrix)
1725     If UBound(matrix) - first < 12 Then Exit Function
1726     For i = 0 To 12
1727         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1729     For i = 0 To 2
1730         For j = 0 To 2
1731             dot = 0#
1732             For k = 0 To 2
1733                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1735             expected = 0#
1736             If i = j Then expected = 1#
1737             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1740     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1746     first = LBound(matrix)
1747     scaleFactor = CDbl(matrix(first + 12))
1748     For j = 0 To 2
1749         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1751     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1756     For i = LBound(values) To UBound(values)
1757         If i > LBound(values) Then text = text & ","
1758         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1760     NumberList = text
End Function

Private Sub BeginEntity()
1764     If swMajor < 34 Then Exit Sub
1765     oldAddToDB = doc.SketchManager.AddToDB
1766     entityModeSaved = True
1767     doc.SketchManager.AddToDB = True
1768     RecordMitigation "addtodb-always"
1769     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1773     If Not entityModeSaved Then Exit Sub
1774     doc.SketchManager.AddToDB = oldAddToDB
1775     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1781     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1783     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1785     Set display = doc.AddDimension2(x, y, z)
1786     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1788     Set value = display.GetDimension2(0)
1789     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1791     value.SystemValue = size
1792     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
1799     Set equations = doc.GetEquationMgr()
1800     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
1802     index = equations.Add2(equations.GetCount(), text, True)
1803     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
1809     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
1811     text = """" & target.FullName & """ = " & rightSide
1812     AddEquation text
1813     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
1814     Set drivenDimensions(drivenCount) = target
1815     drivenExpected(drivenCount) = expected
1816     drivenLabels(drivenCount) = label & ": " & text
1817     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
1822     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
1824         measured = drivenDimensions(i).SystemValue
1825         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1833     Set feature = doc.FeatureByPositionReverse(0)
1834     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1836         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1838     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1844     Set feature = doc.FirstFeature()
1845     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1847         If feature.GetTypeName2() = wanted Then
1848             Set FindFeature = feature
1849             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1852         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1858     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1859     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1865     bodies = SolidBodies()
1866     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1868         properties = body.GetMassProperties(1#)
1869         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1871     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1878     direction(axisIndex) = side
1879     bodies = SolidBodies()
1880     first = True
1881     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1883         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1884         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1889         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1890         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1896     measured = MeasuredVolume()
1897     tolerance = 0.0001 * Abs(expected)
1898     If tolerance < 0.05 Then tolerance = 0.05
1899     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1900     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1905     measured = MeasuredExtreme(axisIndex, side)
1906     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1907     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1908     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1913     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1914     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1915     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1920     Set feature = FindFeature("SheetMetal")
1921     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1923     Set sheetData = feature.GetDefinition()
1924     Require sheetData, "Sheet-Metal feature data unavailable"
1925     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1930             Set allowance = sheetData.GetCustomBendAllowance()
1931             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1933             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1935             measured = allowance.KFactor
    End Select
1937     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1938     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1942     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1943     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
1949     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1951         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1952         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1954         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1956         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
1959     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1961     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
1962     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
1972     baseRoute = ""
1973     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
1974     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1975     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1977     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
1978     If Not feature Is Nothing Then
1979         baseRoute = "insert"
1980         Set BaseFlangeFeature = feature
1981         Exit Function
    End If
1983     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
1987     RecordMitigation "baseflange-doc-example", True, True
1988     PrepareBaseFlange profileFeature, kFactor, False
1989     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1991     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
1992     If Not feature Is Nothing Then
1993         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
1995         Set sheet = FindFeature("SheetMetal")
1996         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
1998         Set sheetData = sheet.GetDefinition()
1999         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2001         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
2003         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
2005         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
2007         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2009         sheetData.ReleaseSelectionAccess
2010         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
2011         baseRoute = "insert"
2012         Set BaseFlangeFeature = feature
2013         Exit Function
    End If
2015     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
2017     RecordMitigation "baseflange-featuredata", True, True
2018     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
2019     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2021     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
2022     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
2024     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
2026     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
2029     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
2031         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
2033         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2036         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
2039     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
2041     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
2043     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2045     Set feature = doc.FeatureManager.CreateFeature(baseData)
2046     If Not feature Is Nothing Then
2047         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
2048         baseRoute = "featuredata"
2049         Set BaseFlangeFeature = feature
2050         Exit Function
    End If
2052     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
2053     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
2059     Set flange = FindFeature("SMBaseFlange")
2060     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
2062     Set baseFlangeData = flange.GetDefinition()
2063     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
2065     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
2066     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
2068         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
2070         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
2073         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
2075         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
2078     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2080     baseFlangeData.ReleaseSelectionAccess
2081     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
2082     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
2087     near = MeasuredExtreme(axisIndex, -side)
2088     far = MeasuredExtreme(axisIndex, side)
2089     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
2090         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
2092         BaseFlangeSide = "wrong"
    Else
2094         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
2099     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
2104     doc.EditUndo2 1
2105     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
2114     Set profileFeature = lastFeature
2115     Require profileFeature, "Base flange profileFeature sketch missing"
2116     origin = planeOffset * 1000#
2117     depth = thickness * 1000#
    ' Step 0: the recipe's side.
2119     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2120     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2121     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2122     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
2124         RecordMitigation "baseflange-thicken-reverse", True, True
2125         BaseFlangeUndo
2126         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
2127         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2128         If verdict = "ok" Then
2129             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
2131             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
2134             RecordMitigation "baseflange-reverse-direction", True, True
2135             BaseFlangeUndo
2136             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
2137             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2138             If verdict = "ok" Then
2139                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
2141                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
2144                 RecordMitigation "baseflange-modify-reverse", True, True
2145                 BaseFlangeUndo
2146                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
2147                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2148                 For Each member In Array("ReverseThickness", "ReverseDirection")
2149                     If verdict = "ok" Then Exit For
2150                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
2151                     FlipBuiltBaseFlange CStr(member), tried
2152                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
2153                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
2154                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
2155                         FlipBuiltBaseFlange CStr(member), tried
2156                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
2159                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
2160                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
2164     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
2165     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
2174     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
2176     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
2177     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2179     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2181     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
2183     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
2185     Set profileSketch = doc.SketchManager.ActiveSketch
2186     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
2188     matrix = TransformValues(profileSketch.ModelToSketchTransform)
2189     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
2190     If IsArray(spanStart) Then
2191         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
2192         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
2193         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
2197         doc.ClearSelection2 True
2198         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2200         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2202         segments = profileSketch.GetSketchSegments()
2203         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2204         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2206         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2208         Set endPoint = profileLine.GetEndPoint2()
2209         Require startPoint, "Converted flange edge has no start point"
2210         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2212         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2214         pb = Array(endPoint.X, endPoint.Y, 0#)
2215         count = 4
    End If
2217     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2218     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2219     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2220     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2221     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2222     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2223     For i = 0 To count - 2
2224         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2225         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2227         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2228         EndEntity
2229         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2232     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2234     doc.SketchManager.InsertSketch True
2235     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2239     Set flangeEdges(0) = edge
2240     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2241     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2249     ReDim edges(count - 1)
2250     ReDim sketches(count - 1)
2251     For i = 0 To count - 1
2252         Set edges(i) = flangeEdges(i)
2253         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2256     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2257     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2258     edgeList = edges
2259     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2261     result = flangeData.AddEdges(edgeList, sketchList)
2262     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2264     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2266     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2268     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2270     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2272     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2274     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2276     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2278     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2280     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2282     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2283     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2285         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2287         flangeData.UseReliefRatio = (reliefMode = 1)
2288         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2290             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2293             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2295             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2299     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2300     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2302     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2303     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2305     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2306     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2307         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2309     Set FlangeFeature = feature
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2319     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2321     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2323     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2324     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2326     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2328     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2329     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2333         RecordMitigation "corner-relief-body-scope", True, True
2334         bodyList = SolidBodies()
2335         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2336         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2338         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2340         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2341         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2342         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2343         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2345         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2346         If reliefError = swCornerReliefError_InvalidBody Then
2347             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2349             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2350             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2352             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2354         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2356     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2357     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2358     For index = LBound(corners) To UBound(corners)
2359         Set cornerItem = corners(index)
2360         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2362             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2364             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2366             cornerItem.SlotWidth = sizeValue
        End If
    Next index
2369     For index = 0 To UBound(corners) - LBound(corners)
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2371         reliefError = cornerData.GetCornerAtIndex(index, holder)
2372         If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2373         Set cornerItem = holder
2374         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": SlotLength"
2376             If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
        End If
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2380     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2381     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2382     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2392     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2394     b = edge.GetEndVertex().GetPoint()
2395     length = PointDistance(a, b)
2396     If kind = "width" Then
2397         If PointDistance(corner, b) < 0.000000001 Then
2398             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2400             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2402         startAt = firstValue: endAt = firstValue + secondValue
    Else
2404         k = 0
2405         For i = 1 To 2
2406             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2408         If b(k) < a(k) Then
2409             swap = a: a = b: b = swap
        End If
2411         startAt = firstValue: endAt = length - secondValue
    End If
2413     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2414     For i = 0 To 2
2415         unit(i) = (b(i) - a(i)) / length
2416         startPoint(i) = a(i) + unit(i) * startAt
2417         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2419     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2426     first = LBound(matrix)
2427     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2428     length = Sqr(du * du + dv * dv)
2429     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2430     nu = -dv / length: nv = du / length
2431     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2432     If component * side < 0 Then
2433         nu = -nu: nv = -nv: component = -component
    End If
2435     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2436     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long) As Object
    ' Point and lengths in metres. A hem folded away from the requested side is
    ' deleted once and rebuilt with Reverse; the side is measured, not assumed.
    Dim feature As Object, attempt As Long, reverseSide As Boolean, before As Double, grew As Boolean, after As Double, measuredText As String
2443     before = MeasuredExtreme(hemAxis, 1)
2444     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2446         doc.ClearSelection2 True
2447         Pick Geom("edge", x, y, z, dx, dy, dz), False, 0
2448         callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap))
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2450         Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2451         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
2452         after = MeasuredExtreme(hemAxis, 1)
2453         If Len(measuredText) > 0 Then measuredText = measuredText & ", "
2454         measuredText = measuredText & "Reverse=" & CStr(reverseSide) & ": " & Replace(Format$(after, "0.0000"), ",", ".") & " mm"
2455         grew = after > before + 0.001
2456         If grew = (hemSide > 0) Then Exit For
2457         If attempt = 1 Then Err.Raise 5, , "Hem folded away from the requested side with both Reverse values (" & callInputs & "); the " & Mid$("XYZ", hemAxis + 1, 1) & "+ extreme of the body was " & Replace(Format$(before, "0.0000"), ",", ".") & " mm before the hem and, after it, " & measuredText & " (a hem toward the requested side must " & IIf(hemSide > 0, "raise", "leave") & " it by more than 0.001 mm)"
2458         RecordMitigation "hem-reverse-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2460         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2462         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side hem selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2464         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the hem folded the wrong way"
2465         reverseSide = True
    Next attempt
2467     If reverseSide Then fallbackSuccesses("hem-reverse-retry") = fallbackSuccesses("hem-reverse-retry") + 1
    stepLabel = currentIdentity & ": GetTypeName2"
2469     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2470     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2475     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2476     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2477         RecordMitigation "hem-edge-at-flange-top", False, True
2478         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2483     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2493     matrix = view.ModelToViewTransform.ArrayData
2494     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2495     first = LBound(matrix)
2496     For i = 0 To 5
2497         ones = 0
2498         zeros = 0
2499         For j = 0 To 2
2500             If i < 3 Then
2501                 value = CDbl(matrix(first + 3 * i + j))
            Else
2503                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2505             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2506             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2508         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2510     For i = 0 To 2
2511         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2518     first = LBound(matrix)
2519     For j = 0 To 2
2520         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2522     For i = 0 To 2
2523         For j = 0 To 2
2524             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2527     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2531     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2539     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2544     For i = 0 To 2
2545         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2547     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2553     stored = record(key)
2554     If convert = 0 Then
2555         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2557         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2568     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2570     matrix = view.ModelToViewTransform.ArrayData
2571     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2573     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2574     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2575     Set found = New Collection
2576     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2578         Set curve = entity.GetCurve()
2579         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2581             If curve.IsLine() Then
2582                 Set record = CreateObject("Scripting.Dictionary")
2583                 record("kind") = "line"
2584                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2586                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2588                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2590                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2593                 parameters = curve.CircleParams
2594                 Set record = CreateObject("Scripting.Dictionary")
2595                 record("kind") = "circle"
2596                 Set record("entity") = entity
2597                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2599                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2604     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2605     chosen = -1
2606     For convert = 0 To 1
2607         ok = True
2608         For Each record In found
2609             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2610             If record("kind") = "line" Then
2611                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2614         If ok Then
2615             chosen = convert
2616             Exit For
        End If
    Next convert
2619     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2620     spaceName = IIf(chosen = 0, "model", "view")
2621     For Each record In found
2622         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2623         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2625     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2631     For Each record In records
2632         If record("kind") = "line" Then
2633             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2634                 Set PlanSingle = record
2635                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2644     For Each record In records
2645         If record("kind") = "circle" Then
2646             If NearFlat(record("a"), point) Then
2647                 Set PlanReference = record
2648                 Exit Function
            End If
        End If
    Next record
2652     For Each record In records
2653         If record("kind") = "line" Then
2654             a = record("a")
2655             b = record("b")
2656             runX = b(0) - a(0)
2657             runY = b(1) - a(1)
2658             size = Sqr(runX * runX + runY * runY)
2659             If size > 0.000000001 Then
2660                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2661                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2662                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2663                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2664                         Set PlanReference = record
2665                         Exit Function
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
2677     dx = second(0) - first(0)
2678     dy = second(1) - first(1)
2679     length = Sqr(dx * dx + dy * dy)
2680     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2681     Set lineRecord = PlanSingle(records, first, second)
2682     If Not lineRecord Is Nothing Then
2683         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2685         DimensionPlan.Add lineRecord
2686         Exit Function
    End If
2688     Set one = PlanReference(records, first, dx / length, dy / length)
2689     Set two = PlanReference(records, second, dx / length, dy / length)
2690     If one Is Nothing Or two Is Nothing Then Exit Function
2691     If one Is two Then Exit Function
2692     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2694     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2696     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2700     On Error GoTo Failed
2701     Pick entity, appendSelection, 0
2702     TryPick = True
2703     Exit Function
Failed:
2705     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2712     doc.ClearSelection2 True
2713     If source Is Nothing Then
2714         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2716         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2719         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2721         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2723         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2725     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2727     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2729     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2730         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2732         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2734         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2736         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2737         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2739     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2745     For Each record In plan
2746         If Len(kinds) > 0 Then kinds = kinds & "+"
2747         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2750     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2752     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2754     doc.ClearSelection2 True
2755     Set pickView = view
2756     i = 0
2757     For Each record In plan
2758         If Not TryPick(record("entity"), i > 0) Then
2759             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2761             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2762             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2764         i = i + 1
    Next record
2766     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2768     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
2770     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
2772     Set display = doc.AddDimension2(textX, textY, 0#)
2773     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
2775     Set dimensionValue = display.GetDimension2(0)
2776     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
2778     measured = dimensionValue.SystemValue / 0.001
2779     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2781     doc.ClearSelection2 True
2782     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2788     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
2790     Set view = drawingInterface.GetFirstView()
2791     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
2793         Set display = view.GetFirstDisplayDimension5()
2794         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
2796             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2797             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
2799             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
2801             If seen.Exists(key) Then
2802                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
2805                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
2808             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
2811         Set view = view.GetNextView()
    Loop
2813     For i = LBound(expected) To UBound(expected)
2814         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
2816         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2817         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
2819             seen.Remove key
        Else
2821             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
2825     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2826     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
2837     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
2839     Set sheetObject = drawingInterface.GetCurrentSheet()
2840     Require sheetObject, "The new drawing has no current sheet"
2841     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
2843     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
2844     labels = Array("base", "vertical", "beside")
2845     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
2846     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
2847     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
2848     For k = 0 To 2
2849         Set activeView = views(k)
2850         axes(k) = ViewDrop(activeView)
2851         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
2853         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
2855     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
2856     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
2857     ReDim expected(UBound(dims))
2858     For index = 0 To UBound(dims)
2859         dimensionItem = dims(index)
2860         expected(index) = CDbl(dimensionItem(0))
2861         chosenView = -1
2862         For k = 0 To 2
2863             If Not cacheDone(k) Then
2864                 Set activeView = views(k)
2865                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
2866                 cacheDone(k) = True
            End If
2868             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
2869             If Not plan Is Nothing Then
2870                 chosenView = k
2871                 Exit For
            End If
        Next k
2874         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
2875         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
2877         outline = activeView.GetOutline()
2878         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
2879         text = ""
    stepLabel = currentIdentity & ": Count"
2881         For k = 0 To plan.Count - 1
2882             If k > 0 Then text = text & " + "
2883             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
2886         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
2888     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2895     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2897     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2898     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2900     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2901     If Err.Number = 0 Then SaveFile path
2902     failureNumber = Err.Number
2903     failure = Err.Description
2904     failingStep = stepLabel
2905     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2907     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2908     stepLabel = failingStep
2909     On Error GoTo 0
2910     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2911     stepLabel = currentIdentity & ": DXF file check"
2912     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
2914     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
2916     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
2918     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
2923     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
2924     Set BreakCornerFeature = NewestFeature()
2925     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2927     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
2933     Set FoldedFlatPattern = FindFeature("FlatPattern")
2934     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
2936     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
2937     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
2938     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
2950     along = distance: across = distance * Tan(angle)
2951     If wantFlipped Then
2952         wanted = across: other = along
    Else
2954         wanted = along: other = across
    End If
2956     flipBit = wantFlipped
2957     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2959         doc.ClearSelection2 True
2960         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
2961         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2963         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
2964         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
2965         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
2967         closeFlag = face.GetClosestPointOn(ex, ey, ez)
2968         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
2969         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
2970         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
2971         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2973         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2975         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2977         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
2978         flipBit = Not flipBit
    Next attempt
2980     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
2981     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
2988     RecordMitigation "fillet3-variable-doc-example", True, True
2989     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2991     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
2993         doc.ClearSelection2 True
2994         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
2997     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
2998     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
3009     RecordMitigation "fillet-variable-featuredata", True, True
3010     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
3011     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
3012     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
3014     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
3016     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
3017     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
3019     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
3020     Set edgeArray(0) = edge
3021     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
3023     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3025     count = filletData.FilletItemsCount
3026     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
3028         RecordMitigation "fillet-variable-access-selections", True, True
3029         firstCount = count
3030         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
3031         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
3033         accessed = filletData.AccessSelections(doc, Nothing)
3034         failureNumber = Err.Number
3035         failure = Err.Description
3036         Err.Clear
3037         On Error GoTo 0
3038         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
3042             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
3043             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
3045         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
3047         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
3049         count = filletData.FilletItemsCount
3050         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3052             If accessed Then filletData.ReleaseSelectionAccess
3053             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
3055         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
3058     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
3060     Set ends(1) = edge.GetEndVertex()
3061     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
3063         Set filletItem = filletData.GetFilletItemAtIndex(index)
3064         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
3065         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
3067         point = filletItem.GetPoint()
3068         failure = Err.Description
3069         If Err.Number <> 0 Then point = Empty
3070         Err.Clear
3071         On Error GoTo 0
3072         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
3073         matched = -1
3074         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
3076             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
3078         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
3079         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
3080         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
3082         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
3085     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
3087     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
3088     If VariableFilletFeatureData Is Nothing Then
3089         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
3091         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
3096     If value Then
3097         YesNo = "True"
    Else
3099         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3108     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3110     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3112     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3113     If selected Or after = before + 1 Then
3114         If Not selected Then
3115             RecordMitigation "feature-select2-false-but-selected", True, True
3116             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
3118         Exit Sub
    End If
3120     If Len(byNameType) > 0 Then
3121         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3123         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3125         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
3126             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
3127             Exit Sub
        End If
    End If
3130     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Sub SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
3136     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
3137     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3139         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
3141         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3143         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
3144         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
3145         If grew = 1 Then
3146             If i > 0 Then
3147                 RecordMitigation "start-point-select-type", True, True
3148                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
3150             Exit Sub
        End If
    Next i
3153     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Sub

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
3159     If candidate Is Nothing Then
3160         Set made = NewestFeature()
    Else
3162         Set made = candidate
    End If
3164     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
3166     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
3168     shown = made.Name
3169     For Each piece In Split(LCase$(wanted), "|")
3170         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
3172     If shown = beforeName Or Not found Then
3173         stepLabel = currentIdentity & ": " & apiName
3174         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
3176     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
3181     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
3183     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
3187     If returned Then Exit Sub
3188     RecordMitigation "variable-helix-call-returned-false", False, True
3189     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
3197     Set helixData = helix.GetDefinition()
3198     If helixData Is Nothing Then
3199         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3200         Exit Sub
    End If
3202     pitchCount = "n/a"
3203     If wantVariable Then
3204         pitchCount = "unreadable"
3205         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3207         pitchCount = CStr(helixData.PitchCount)
3208         If Err.Number <> 0 Then pitchCount = "unreadable"
3209         Err.Clear
3210         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3213     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3215     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3220     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3221     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3223         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3225     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3227         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3229     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3231         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3233     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3234     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3241     doc.ClearSelection2 True
3242     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3243     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3245     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3246     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3247     HelixReadBack made, expected, label, False
3248     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Defined by pitch and revolution; every later
    ' region's Height argument carries its cumulative revolutions.
    Dim beforeName As String, candidate As Object, made As Object, i As Long
    stepLabel = currentIdentity & ": ClearSelection2"
3256     doc.ClearSelection2 True
3257     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3258     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3260     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, swHelixDefinedBy_PitchAndRevolution, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3262     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3263     For i = 1 To (UBound(regions) + 1) \ 3 - 1
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3265         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(regions(3 * i), regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3268     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3269     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3270     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3271     Set BuildVariableHelix = made
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve (mark 0) and coincident with its start point (mark 1).
    Dim beforeName As String, made As Object, summary As String
    stepLabel = currentIdentity & ": ClearSelection2"
3278     doc.ClearSelection2 True
3279     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3280     SelectStartPoint x, y, z
3281     summary = SelectionSummary()
3282     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3284     Set made = doc.FeatureManager.InsertRefPlane(swRefPlaneReferenceConstraint_Perpendicular, 0#, swRefPlaneReferenceConstraint_Coincident, 0#, 0, 0#)
3285     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3286     Set PlaneNormalToCurve = made
End Function

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3292     doc.ClearSelection2 True
3293     sketchPlane = "on_plane"
3294     Require planeFeature, "Profile plane was not built"
3295     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3297     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3299     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3304     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3305     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3306     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3313     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3315     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3317     Set centrePoint = circleSegment.GetCenterPoint2()
3318     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3320     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3322     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3324     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3326     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3328     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3329     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3331     doc.SketchAddConstraints "sgATPIERCE"
3332     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3333     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3335     doc.ClearSelection2 True
3336     Exit Sub
Skipped:
3338     reason = Err.Description
3339     On Error Resume Next
3340     RecordMitigation "pierce-relation-skipped", True, True
3341     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3342     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3344     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3348     Select Case index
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
3460     Select Case index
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
3572     Select Case index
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
3584     Select Case index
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
3696     checkFailures = ""
3697     checkReport = ""
3698     Select Case index
        Case 0
3700             ExpectVolume 6000.0#
3701             ExpectBound 0, -1, -10.0#
3702             ExpectBound 1, -1, -15.0#
3703             ExpectBound 2, -1, 0.0#
3704             ExpectBound 0, 1, 10.0#
3705             ExpectBound 1, 1, 15.0#
3706             ExpectBound 2, 1, 10.0#
        Case 1
3708             ExpectVolume 7200.0#
3709             ExpectBound 0, -1, -10.0#
3710             ExpectBound 1, -1, -15.0#
3711             ExpectBound 2, -1, 0.0#
3712             ExpectBound 0, 1, 10.0#
3713             ExpectBound 1, 1, 15.0#
3714             ExpectBound 2, 1, 12.0#
        Case 2
3716             ExpectVolume 62831.85#
3717             ExpectBound 0, -1, -30.0#
3718             ExpectBound 1, -1, -30.0#
3719             ExpectBound 2, -1, 0.0#
3720             ExpectBound 0, 1, 30.0#
3721             ExpectBound 1, 1, 30.0#
3722             ExpectBound 2, 1, 40.0#
        Case 3
3724             ExpectVolume 47123.89#
3725             ExpectBound 2, -1, 0.0#
3726             ExpectBound 2, 1, 40.0#
        Case 4
3728             ExpectVolume 5803.65#
3729             ExpectBound 0, -1, -10.0#
3730             ExpectBound 1, -1, -15.0#
3731             ExpectBound 2, -1, 0.0#
3732             ExpectBound 0, 1, 10.0#
3733             ExpectBound 1, 1, 15.0#
3734             ExpectBound 2, 1, 10.0#
        Case 5
3736             ExpectVolume 5671.7#
3737             ExpectBound 0, -1, -10.0#
3738             ExpectBound 1, -1, -15.0#
3739             ExpectBound 2, -1, 0.0#
3740             ExpectBound 0, 1, 10.0#
3741             ExpectBound 1, 1, 15.0#
3742             ExpectBound 2, 1, 10.0#
        Case 6
3744             ExpectVolume 5991.42#
3745             ExpectBound 0, -1, -10.0#
3746             ExpectBound 1, -1, -15.0#
3747             ExpectBound 2, -1, 0.0#
3748             ExpectBound 0, 1, 10.0#
3749             ExpectBound 1, 1, 15.0#
3750             ExpectBound 2, 1, 10.0#
        Case 7
3752             ExpectVolume 5980.69#
3753             ExpectBound 0, -1, -10.0#
3754             ExpectBound 1, -1, -15.0#
3755             ExpectBound 2, -1, 0.0#
3756             ExpectBound 0, 1, 10.0#
3757             ExpectBound 1, 1, 15.0#
3758             ExpectBound 2, 1, 10.0#
        Case 8
3760             ExpectVolume 5982.83#
3761             ExpectBound 0, -1, -10.0#
3762             ExpectBound 1, -1, -15.0#
3763             ExpectBound 2, -1, 0.0#
3764             ExpectBound 0, 1, 10.0#
3765             ExpectBound 1, 1, 15.0#
3766             ExpectBound 2, 1, 10.0#
        Case 9
3768             ExpectBound 0, -1, -10.0#
3769             ExpectBound 1, -1, -15.0#
3770             ExpectBound 2, -1, 0.0#
3771             ExpectBound 0, 1, 10.0#
3772             ExpectBound 1, 1, 15.0#
3773             ExpectBound 2, 1, 10.0#
        Case 10
3775             ExpectBound 0, -1, -10.0#
3776             ExpectBound 1, -1, -15.0#
3777             ExpectBound 2, -1, 0.0#
3778             ExpectBound 0, 1, 10.0#
3779             ExpectBound 1, 1, 15.0#
3780             ExpectBound 2, 1, 10.0#
        Case 11
3782             ExpectVolume 5990.0#
3783             ExpectBound 0, -1, -10.0#
3784             ExpectBound 1, -1, -15.0#
3785             ExpectBound 2, -1, 0.0#
3786             ExpectBound 0, 1, 10.0#
3787             ExpectBound 1, 1, 15.0#
3788             ExpectBound 2, 1, 10.0#
        Case 12
3790             ExpectVolume 5977.5#
3791             ExpectBound 0, -1, -10.0#
3792             ExpectBound 1, -1, -15.0#
3793             ExpectBound 2, -1, 0.0#
3794             ExpectBound 0, 1, 10.0#
3795             ExpectBound 1, 1, 15.0#
3796             ExpectBound 2, 1, 10.0#
        Case 13
3798             ExpectVolume 5980.0#
3799             ExpectBound 0, -1, -10.0#
3800             ExpectBound 1, -1, -15.0#
3801             ExpectBound 2, -1, 0.0#
3802             ExpectBound 0, 1, 10.0#
3803             ExpectBound 1, 1, 15.0#
3804             ExpectBound 2, 1, 10.0#
        Case 14
3806             ExpectVolume 5980.0#
3807             ExpectBound 0, -1, -10.0#
3808             ExpectBound 1, -1, -15.0#
3809             ExpectBound 2, -1, 0.0#
3810             ExpectBound 0, 1, 10.0#
3811             ExpectBound 1, 1, 15.0#
3812             ExpectBound 2, 1, 10.0#
        Case 15
3814             ExpectVolume 5976.91#
3815             ExpectBound 0, -1, -10.0#
3816             ExpectBound 1, -1, -15.0#
3817             ExpectBound 2, -1, 0.0#
3818             ExpectBound 0, 1, 10.0#
3819             ExpectBound 1, 1, 15.0#
3820             ExpectBound 2, 1, 10.0#
        Case 16
3822             ExpectVolume 5976.91#
3823             ExpectBound 0, -1, -10.0#
3824             ExpectBound 1, -1, -15.0#
3825             ExpectBound 2, -1, 0.0#
3826             ExpectBound 0, 1, 10.0#
3827             ExpectBound 1, 1, 15.0#
3828             ExpectBound 2, 1, 10.0#
        Case 17
3830             ExpectVolume 2098.5#
3831             ExpectBound 0, -1, -10.0#
3832             ExpectBound 1, -1, -15.0#
3833             ExpectBound 2, -1, 0.0#
3834             ExpectBound 0, 1, 10.0#
3835             ExpectBound 1, 1, 15.0#
3836             ExpectBound 2, 1, 10.0#
        Case 18
3838             ExpectVolume 2672.0#
3839             ExpectBound 0, -1, -10.0#
3840             ExpectBound 1, -1, -15.0#
3841             ExpectBound 2, -1, 0.0#
3842             ExpectBound 0, 1, 10.0#
3843             ExpectBound 1, 1, 15.0#
3844             ExpectBound 2, 1, 10.0#
        Case 19
3846             ExpectVolume 11623.01#
3847             ExpectBound 0, -1, 0.0#
3848             ExpectBound 1, -1, 0.0#
3849             ExpectBound 2, -1, 0.0#
3850             ExpectBound 0, 1, 60.0#
3851             ExpectBound 1, 1, 40.0#
3852             ExpectBound 2, 1, 5.0#
        Case 20
3854             ExpectVolume 11497.35#
3855             ExpectBound 0, -1, 0.0#
3856             ExpectBound 1, -1, 0.0#
3857             ExpectBound 2, -1, 0.0#
3858             ExpectBound 0, 1, 60.0#
3859             ExpectBound 1, 1, 40.0#
3860             ExpectBound 2, 1, 5.0#
        Case 21
3862             ExpectVolume 13288.94#
3863             ExpectBound 0, -1, -30.0#
3864             ExpectBound 1, -1, -30.0#
3865             ExpectBound 2, -1, 0.0#
3866             ExpectBound 0, 1, 30.0#
3867             ExpectBound 1, 1, 30.0#
3868             ExpectBound 2, 1, 5.0#
        Case 22
3870             ExpectVolume 13006.19#
3871             ExpectBound 0, -1, -30.0#
3872             ExpectBound 1, -1, -30.0#
3873             ExpectBound 2, -1, 0.0#
3874             ExpectBound 0, 1, 30.0#
3875             ExpectBound 1, 1, 30.0#
3876             ExpectBound 2, 1, 5.0#
        Case 23
3878             ExpectVolume 6250.0#
3879             ExpectBound 0, -1, -10.0#
3880             ExpectBound 1, -1, -20.0#
3881             ExpectBound 2, -1, 0.0#
3882             ExpectBound 0, 1, 10.0#
3883             ExpectBound 1, 1, 20.0#
3884             ExpectBound 2, 1, 10.0#
        Case 24
3886             ExpectVolume 6300.0#
3887             ExpectBound 0, -1, -10.0#
3888             ExpectBound 1, -1, -20.0#
3889             ExpectBound 2, -1, 0.0#
3890             ExpectBound 0, 1, 10.0#
3891             ExpectBound 1, 1, 20.0#
3892             ExpectBound 2, 1, 10.0#
        Case 25
3894             ExpectVolume 825.71#
        Case 26
3896             ExpectVolume 1290.17#
        Case 27
3898             ExpectBound 0, -1, -10.0#
3899             ExpectBound 1, -1, -10.0#
3900             ExpectBound 2, -1, 0.0#
3901             ExpectBound 0, 1, 10.0#
3902             ExpectBound 1, 1, 10.0#
3903             ExpectBound 2, 1, 30.0#
        Case 28
3905             ExpectBound 0, -1, -10.0#
3906             ExpectBound 1, -1, -10.0#
3907             ExpectBound 2, -1, 0.0#
3908             ExpectBound 0, 1, 10.0#
3909             ExpectBound 1, 1, 10.0#
3910             ExpectBound 2, 1, 40.0#
        Case 29
3912             ExpectVolume 6000.0#
3913             ExpectSize 0, 20.0#
3914             ExpectSize 1, 30.0#
3915             ExpectSize 2, 10.0#
        Case 30
3917             ExpectVolume 9375.0#
3918             ExpectSize 0, 25.0#
3919             ExpectSize 1, 30.0#
3920             ExpectSize 2, 12.5#
        Case 31
3922             ExpectVolume 392.7#
3923             ExpectBound 0, -1, -5.0#
3924             ExpectBound 1, -1, -5.0#
3925             ExpectBound 2, -1, 15.0#
3926             ExpectBound 0, 1, 5.0#
3927             ExpectBound 1, 1, 5.0#
3928             ExpectBound 2, 1, 20.0#
        Case 32
3930             ExpectVolume 392.7#
3931             ExpectBound 0, -1, -5.0#
3932             ExpectBound 1, -1, -5.0#
3933             ExpectBound 2, -1, 20.0#
3934             ExpectBound 0, 1, 5.0#
3935             ExpectBound 1, 1, 5.0#
3936             ExpectBound 2, 1, 25.0#
        Case 33
3938             ExpectVolume 299.43#
        Case 34
3940             ExpectVolume 318.09#
        Case 35
3942             ExpectVolume 6000.0#
3943             ExpectBound 0, -1, -10.0#
3944             ExpectBound 1, -1, -15.0#
3945             ExpectBound 2, -1, 0.0#
3946             ExpectBound 0, 1, 10.0#
3947             ExpectBound 1, 1, 15.0#
3948             ExpectBound 2, 1, 10.0#
        Case 36
3950             ExpectVolume 6000.0#
3951             ExpectBound 0, -1, -10.0#
3952             ExpectBound 1, -1, -15.0#
3953             ExpectBound 2, -1, 0.0#
3954             ExpectBound 0, 1, 10.0#
3955             ExpectBound 1, 1, 15.0#
3956             ExpectBound 2, 1, 10.0#
        Case 37
3958             ExpectVolume 392.7#
3959             ExpectSize 0, 5.0#
3960             ExpectSize 1, 5.0#
3961             ExpectSize 2, 20.0#
        Case 38
3963             ExpectVolume 12000.0#
3964             ExpectBound 0, -1, 0.0#
3965             ExpectBound 1, -1, 0.0#
3966             ExpectBound 2, -1, 0.0#
3967             ExpectBound 0, 1, 100.0#
3968             ExpectBound 1, 1, 60.0#
3969             ExpectBound 2, 1, 2.0#
3970             ExpectSheet "bend_radius", 1.0#
3971             ExpectSheet "k_factor", 0.44#
3972             ExpectSheet "thickness", 2.0#
        Case 39
3974             ExpectVolume 15000.0#
3975             ExpectBound 0, -1, 0.0#
3976             ExpectBound 1, -1, 0.0#
3977             ExpectBound 2, -1, 0.0#
3978             ExpectBound 0, 1, 100.0#
3979             ExpectBound 1, 1, 60.0#
3980             ExpectBound 2, 1, 2.5#
3981             ExpectSheet "bend_radius", 1.0#
3982             ExpectSheet "k_factor", 0.44#
3983             ExpectSheet "thickness", 2.5#
        Case 40
3985             ExpectVolume 15428.32#
3986             ExpectBound 0, -1, 0.0#
3987             ExpectBound 1, -1, 0.0#
3988             ExpectBound 2, -1, 0.0#
3989             ExpectBound 0, 1, 100.0#
3990             ExpectBound 2, 1, 20.0#
3991             ExpectSheet "bend_radius", 1.0#
3992             ExpectSheet "k_factor", 0.44#
3993             ExpectSheet "thickness", 2.0#
        Case 41
3995             ExpectVolume 16428.32#
3996             ExpectBound 0, -1, 0.0#
3997             ExpectBound 1, -1, 0.0#
3998             ExpectBound 2, -1, 0.0#
3999             ExpectBound 0, 1, 100.0#
4000             ExpectBound 2, 1, 25.0#
4001             ExpectSheet "bend_radius", 1.0#
4002             ExpectSheet "k_factor", 0.44#
4003             ExpectSheet "thickness", 2.0#
        Case 42
4005             ExpectSheet "bend_radius", 1.0#
4006             ExpectSheet "k_factor", 0.44#
4007             ExpectSheet "thickness", 2.0#
        Case 43
4009             ExpectSheet "bend_radius", 1.0#
4010             ExpectSheet "k_factor", 0.44#
4011             ExpectSheet "thickness", 2.0#
        Case 44
4013             ExpectSheet "bend_radius", 1.0#
4014             ExpectSheet "k_factor", 0.44#
4015             ExpectSheet "thickness", 2.0#
        Case 45
4017             ExpectBound 0, -1, 0.0#
4018             ExpectBound 1, -1, 0.0#
4019             ExpectBound 2, -1, 0.0#
4020             ExpectBound 0, 1, 100.0#
4021             ExpectBound 2, 1, 20.0#
4022             ExpectSheet "bend_radius", 1.0#
4023             ExpectSheet "k_factor", 0.44#
4024             ExpectSheet "thickness", 2.0#
        Case 46
4026             ExpectBound 0, -1, 0.0#
4027             ExpectBound 1, -1, 0.0#
4028             ExpectBound 2, -1, 0.0#
4029             ExpectBound 0, 1, 100.0#
4030             ExpectBound 2, 1, 20.0#
4031             ExpectSheet "bend_radius", 1.0#
4032             ExpectSheet "k_factor", 0.44#
4033             ExpectSheet "thickness", 2.0#
        Case 47
4035             ExpectVolume 15428.32#
4036             ExpectBound 0, -1, 0.0#
4037             ExpectBound 1, -1, 0.0#
4038             ExpectBound 2, -1, 0.0#
4039             ExpectBound 0, 1, 100.0#
4040             ExpectBound 2, 1, 20.0#
4041             ExpectSheet "bend_radius", 1.0#
4042             ExpectSheet "k_factor", 0.44#
4043             ExpectSheet "thickness", 2.0#
        Case 49
4045             ExpectBound 0, -1, 0.0#
4046             ExpectBound 1, -1, 0.0#
4047             ExpectBound 2, -1, 0.0#
4048             ExpectBound 2, 1, 20.0#
4049             ExpectSheet "bend_radius", 1.0#
4050             ExpectSheet "k_factor", 0.44#
4051             ExpectSheet "thickness", 2.0#
        Case 50
4053             ExpectBound 0, -1, 0.0#
4054             ExpectBound 1, -1, 0.0#
4055             ExpectBound 2, -1, 0.0#
4056             ExpectBound 2, 1, 20.0#
4057             ExpectSheet "bend_radius", 1.0#
4058             ExpectSheet "k_factor", 0.44#
4059             ExpectSheet "thickness", 2.0#
        Case 51
4061             ExpectBound 0, -1, 0.0#
4062             ExpectBound 1, -1, 0.0#
4063             ExpectBound 2, -1, 0.0#
4064             ExpectBound 2, 1, 20.0#
4065             ExpectSheet "bend_radius", 1.0#
4066             ExpectSheet "k_factor", 0.44#
4067             ExpectSheet "thickness", 2.0#
        Case 52
4069             ExpectBound 0, -1, 0.0#
4070             ExpectBound 1, -1, 0.0#
4071             ExpectBound 2, -1, 0.0#
4072             ExpectBound 2, 1, 20.0#
4073             ExpectSheet "bend_radius", 1.0#
4074             ExpectSheet "k_factor", 0.44#
4075             ExpectSheet "thickness", 2.0#
        Case 53
4077             ExpectBound 0, -1, 0.0#
4078             ExpectBound 1, -1, 0.0#
4079             ExpectBound 2, -1, 0.0#
4080             ExpectBound 2, 1, 20.0#
4081             ExpectSheet "bend_radius", 1.0#
4082             ExpectSheet "k_factor", 0.44#
4083             ExpectSheet "thickness", 2.0#
        Case 54
4085             ExpectBound 0, -1, 0.0#
4086             ExpectBound 1, -1, 0.0#
4087             ExpectBound 2, -1, 0.0#
4088             ExpectBound 2, 1, 20.0#
4089             ExpectSheet "bend_radius", 1.0#
4090             ExpectSheet "k_factor", 0.44#
4091             ExpectSheet "thickness", 2.0#
        Case 55
4093             ExpectVolume 16970.8#
4094             ExpectSheet "bend_radius", 1.0#
4095             ExpectSheet "k_factor", 0.44#
4096             ExpectSheet "thickness", 2.0#
        Case 56
4098             ExpectVolume 17027.88#
4099             ExpectSheet "bend_radius", 1.0#
4100             ExpectSheet "k_factor", 0.44#
4101             ExpectSheet "thickness", 2.0#
        Case 60
4103             ExpectVolume 16970.8#
4104             ExpectSheet "bend_radius", 1.0#
4105             ExpectSheet "k_factor", 0.44#
4106             ExpectSheet "thickness", 2.0#
        Case 61
4108             ExpectSheet "bend_radius", 1.0#
4109             ExpectSheet "k_factor", 0.44#
4110             ExpectSheet "thickness", 2.0#
        Case 62
4112             ExpectBound 0, -1, 0.0#
4113             ExpectBound 1, -1, 0.0#
4114             ExpectBound 2, -1, 0.0#
4115             ExpectBound 2, 1, 20.0#
4116             ExpectSheet "bend_radius", 1.0#
4117             ExpectSheet "k_factor", 0.44#
4118             ExpectSheet "thickness", 2.0#
        Case 63
4120             ExpectVolume 15428.32#
4121             ExpectSheet "bend_radius", 1.0#
4122             ExpectSheet "k_factor", 0.44#
4123             ExpectSheet "thickness", 2.0#
        Case 64
4125             ExpectVolume 15428.32#
4126             ExpectSheet "bend_radius", 1.0#
4127             ExpectSheet "k_factor", 0.44#
4128             ExpectSheet "thickness", 2.0#
        Case 65
4130             ExpectVolume 15428.32#
4131             ExpectSheet "bend_radius", 1.0#
4132             ExpectSheet "k_factor", 0.44#
4133             ExpectSheet "thickness", 2.0#
        Case 66
4135             ExpectVolume 15428.32#
4136             ExpectSheet "bend_radius", 1.0#
4137             ExpectSheet "k_factor", 0.44#
4138             ExpectSheet "thickness", 2.0#
        Case 67
4140             ExpectVolume 11996.14#
4141             ExpectBound 0, -1, 0.0#
4142             ExpectBound 1, -1, 0.0#
4143             ExpectBound 2, -1, 0.0#
4144             ExpectBound 0, 1, 100.0#
4145             ExpectBound 1, 1, 60.0#
4146             ExpectBound 2, 1, 2.0#
4147             ExpectSheet "bend_radius", 1.0#
4148             ExpectSheet "k_factor", 0.44#
4149             ExpectSheet "thickness", 2.0#
        Case 68
4151             ExpectVolume 11989.27#
4152             ExpectBound 0, -1, 0.0#
4153             ExpectBound 1, -1, 0.0#
4154             ExpectBound 2, -1, 0.0#
4155             ExpectBound 0, 1, 100.0#
4156             ExpectBound 1, 1, 60.0#
4157             ExpectBound 2, 1, 2.0#
4158             ExpectSheet "bend_radius", 1.0#
4159             ExpectSheet "k_factor", 0.44#
4160             ExpectSheet "thickness", 2.0#
        Case 69
4162             ExpectVolume 11984.55#
4163             ExpectBound 0, -1, 0.0#
4164             ExpectBound 1, -1, 0.0#
4165             ExpectBound 2, -1, 0.0#
4166             ExpectBound 0, 1, 100.0#
4167             ExpectBound 1, 1, 60.0#
4168             ExpectBound 2, 1, 2.0#
4169             ExpectSheet "bend_radius", 1.0#
4170             ExpectSheet "k_factor", 0.44#
4171             ExpectSheet "thickness", 2.0#
        Case 70
4173             ExpectVolume 11943.45#
4174             ExpectBound 0, -1, 0.0#
4175             ExpectBound 1, -1, 0.0#
4176             ExpectBound 2, -1, 0.0#
4177             ExpectBound 0, 1, 100.0#
4178             ExpectBound 1, 1, 60.0#
4179             ExpectBound 2, 1, 2.0#
4180             ExpectSheet "bend_radius", 1.0#
4181             ExpectSheet "k_factor", 0.44#
4182             ExpectSheet "thickness", 2.0#
        Case 71
4184             ExpectVolume 11830.35#
4185             ExpectBound 0, -1, 0.0#
4186             ExpectBound 1, -1, 0.0#
4187             ExpectBound 2, -1, 0.0#
4188             ExpectBound 0, 1, 100.0#
4189             ExpectBound 1, 1, 60.0#
4190             ExpectBound 2, 1, 2.0#
4191             ExpectSheet "bend_radius", 1.0#
4192             ExpectSheet "k_factor", 0.44#
4193             ExpectSheet "thickness", 2.0#
        Case 72
4195             ExpectVolume 11660.71#
4196             ExpectBound 0, -1, 0.0#
4197             ExpectBound 1, -1, 0.0#
4198             ExpectBound 2, -1, 0.0#
4199             ExpectBound 0, 1, 100.0#
4200             ExpectBound 1, 1, 60.0#
4201             ExpectBound 2, 1, 2.0#
4202             ExpectSheet "bend_radius", 1.0#
4203             ExpectSheet "k_factor", 0.44#
4204             ExpectSheet "thickness", 2.0#
        Case 73
4206             ExpectVolume 11660.71#
4207             ExpectBound 0, -1, 0.0#
4208             ExpectBound 1, -1, 0.0#
4209             ExpectBound 2, -1, 0.0#
4210             ExpectBound 0, 1, 100.0#
4211             ExpectBound 1, 1, 60.0#
4212             ExpectBound 2, 1, 2.0#
4213             ExpectSheet "bend_radius", 1.0#
4214             ExpectSheet "k_factor", 0.44#
4215             ExpectSheet "thickness", 2.0#
        Case 97
4217             ExpectVolume 792.06#
4218             ExpectBound 0, -1, -11.0#
4219             ExpectBound 1, -1, -0.997#
4220             ExpectBound 2, -1, -11.0#
4221             ExpectBound 0, 1, 11.0#
4222             ExpectBound 1, 1, 20.997#
4223             ExpectBound 2, 1, 11.0#
        Case 98
4225             ExpectVolume 792.06#
4226             ExpectBound 0, -1, -11.0#
4227             ExpectBound 1, -1, -20.997#
4228             ExpectBound 2, -1, -11.0#
4229             ExpectBound 0, 1, 11.0#
4230             ExpectBound 1, 1, 0.997#
4231             ExpectBound 2, 1, 11.0#
        Case 99
4233             ExpectVolume 792.06#
4234             ExpectBound 0, -1, -11.0#
4235             ExpectBound 1, -1, -0.997#
4236             ExpectBound 2, -1, -11.0#
4237             ExpectBound 0, 1, 11.0#
4238             ExpectBound 1, 1, 20.997#
4239             ExpectBound 2, 1, 11.0#
        Case 100
4241             ExpectVolume 792.06#
4242             ExpectBound 0, -1, -11.0#
4243             ExpectBound 1, -1, -0.997#
4244             ExpectBound 2, -1, -11.0#
4245             ExpectBound 0, 1, 11.0#
4246             ExpectBound 1, 1, 20.997#
4247             ExpectBound 2, 1, 11.0#
        Case 101
4249             ExpectVolume 792.06#
4250             ExpectBound 0, -1, -11.0#
4251             ExpectBound 1, -1, -0.997#
4252             ExpectBound 2, -1, -11.0#
4253             ExpectBound 0, 1, 11.0#
4254             ExpectBound 1, 1, 20.997#
4255             ExpectBound 2, 1, 11.0#
        Case 102
4257             ExpectVolume 1580.51#
4258             ExpectBound 1, -1, -1.0#
4259             ExpectBound 1, 1, 1.0#
4260             ExpectSize 0, 59.512#
4261             ExpectSize 1, 2.0#
4262             ExpectSize 2, 57.023#
        Case 103
4264             ExpectBound 1, -1, -0.997#
4265             ExpectBound 1, 1, 20.998#
4266             ExpectSize 0, 28.612#
4267             ExpectSize 1, 21.995#
4268             ExpectSize 2, 28.173#
        Case 104
4270             ExpectBound 0, -1, -11.0#
4271             ExpectBound 1, -1, -0.997#
4272             ExpectBound 2, -1, -11.0#
4273             ExpectBound 0, 1, 11.0#
4274             ExpectBound 2, 1, 11.0#
        Case 105
4276             ExpectVolume 9608.63#
4277             ExpectBound 0, -1, 0.0#
4278             ExpectBound 1, -1, 0.0#
4279             ExpectBound 2, -1, 0.0#
4280             ExpectBound 0, 1, 40.0#
4281             ExpectBound 1, 1, 30.0#
4282             ExpectBound 2, 1, 30.0#
    End Select
4284     FinishChecks
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
4288     Select Case index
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
4400     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4404     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4410     Select Case index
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
4486             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4487             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4489             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4490             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4492             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4493             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4495             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4496             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4498             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4499             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4501             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4502             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4504             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4505             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4507             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4508             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4510             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4511             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4513             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4514             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4516             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4517             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4519             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4520             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4522             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4523             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4525             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4526             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4528             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4529             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4531             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4532             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4534             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4535             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4537             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4538             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4540             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4541             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4543             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4544             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4546             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4547             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4549             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4550             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4552             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4553             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
4564             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Function DependencyIds(ByVal index As Long) As String
4569     Select Case index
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
4602     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4605     doc.ClearSelection2 True
4606     StartSketch "XY", Nothing, 0.0#
4607     p = LocalPoint(0.0#, 0.0#, 0.0#)
4608     q = p
4609     p(0) = p(0) - 0.01#
4610     p(1) = p(1) - 0.015#
4611     q(0) = q(0) + 0.01#
4612     q(1) = q(1) + 0.015#
4613     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4614     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4616     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4617     EndEntity
4618     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4619     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4620     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4622     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4624     doc.SketchManager.InsertSketch True
4625     Set feature = NewestFeature()
4626     Remember "0", feature
4627     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4630     doc.ClearSelection2 True
4631     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4633     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4635     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4636     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4644     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4645     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4647     doc.ClearSelection2 True
4648     StartSketch "XY", Nothing, 0.0#
4649     p = LocalPoint(0.0#, 0.0#, 0.0#)
4650     q = p
4651     p(0) = p(0) - 0.01#
4652     p(1) = p(1) - 0.015#
4653     q(0) = q(0) + 0.01#
4654     q(1) = q(1) + 0.015#
4655     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4656     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4658     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4659     EndEntity
4660     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4661     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4662     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4664     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4666     doc.SketchManager.InsertSketch True
4667     Set feature = NewestFeature()
4668     Remember "0", feature
4669     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4672     doc.ClearSelection2 True
4673     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4675     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4677     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4678     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4687     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4690     doc.ClearSelection2 True
4691     StartSketch "XZ", Nothing, 0.0#
4692     p = LocalPoint(0.02#, 0.0#, 0.0#)
4693     q = LocalPoint(0.03#, 0.0#, 0.04#)
4694     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4695     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4697     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4698     EndEntity
4699     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4700     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4701     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4703     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4705     doc.SketchManager.InsertSketch True
4706     Set feature = NewestFeature()
4707     Remember "0", feature
4708     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4711     doc.ClearSelection2 True
4712     Set feature = Ref("last")
4713     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4715     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4717     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4719     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4721     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4722     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4731     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4734     doc.ClearSelection2 True
4735     StartSketch "XZ", Nothing, 0.0#
4736     p = LocalPoint(0.02#, 0.0#, 0.0#)
4737     q = LocalPoint(0.03#, 0.0#, 0.04#)
4738     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4739     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4741     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4742     EndEntity
4743     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4744     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4745     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4747     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4749     doc.SketchManager.InsertSketch True
4750     Set feature = NewestFeature()
4751     Remember "0", feature
4752     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4755     doc.ClearSelection2 True
4756     Set feature = Ref("last")
4757     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4759     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4761     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4763     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4765     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4766     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4775     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4778     doc.ClearSelection2 True
4779     StartSketch "XY", Nothing, 0.0#
4780     p = LocalPoint(0.0#, 0.0#, 0.0#)
4781     q = p
4782     p(0) = p(0) - 0.01#
4783     p(1) = p(1) - 0.015#
4784     q(0) = q(0) + 0.01#
4785     q(1) = q(1) + 0.015#
4786     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4787     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4789     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4790     EndEntity
4791     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4792     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4793     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4795     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4797     doc.SketchManager.InsertSketch True
4798     Set feature = NewestFeature()
4799     Remember "0", feature
4800     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4803     doc.ClearSelection2 True
4804     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4806     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4808     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4809     Remember "1", feature
4810     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4811     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4813     doc.ClearSelection2 True
4814     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4815     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4817     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4818     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4827     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4830     doc.ClearSelection2 True
4831     StartSketch "XY", Nothing, 0.0#
4832     p = LocalPoint(0.0#, 0.0#, 0.0#)
4833     q = p
4834     p(0) = p(0) - 0.01#
4835     p(1) = p(1) - 0.015#
4836     q(0) = q(0) + 0.01#
4837     q(1) = q(1) + 0.015#
4838     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4839     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4841     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4842     EndEntity
4843     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4844     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4845     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4849     doc.SketchManager.InsertSketch True
4850     Set feature = NewestFeature()
4851     Remember "0", feature
4852     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4855     doc.ClearSelection2 True
4856     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4858     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4860     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4861     Remember "1", feature
4862     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4865     doc.ClearSelection2 True
4866     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4867     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4869     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
4870     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4878     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4879     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4881     doc.ClearSelection2 True
4882     StartSketch "XY", Nothing, 0.0#
4883     p = LocalPoint(0.0#, 0.0#, 0.0#)
4884     q = p
4885     p(0) = p(0) - 0.01#
4886     p(1) = p(1) - 0.015#
4887     q(0) = q(0) + 0.01#
4888     q(1) = q(1) + 0.015#
4889     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4890     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4892     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4893     EndEntity
4894     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4895     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4896     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4898     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4900     doc.SketchManager.InsertSketch True
4901     Set feature = NewestFeature()
4902     Remember "0", feature
4903     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4906     doc.ClearSelection2 True
4907     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4909     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4911     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4912     Remember "1", feature
4913     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4916     doc.ClearSelection2 True
4917     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4919     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4920     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4921     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4929     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4930     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4932     doc.ClearSelection2 True
4933     StartSketch "XY", Nothing, 0.0#
4934     p = LocalPoint(0.0#, 0.0#, 0.0#)
4935     q = p
4936     p(0) = p(0) - 0.01#
4937     p(1) = p(1) - 0.015#
4938     q(0) = q(0) + 0.01#
4939     q(1) = q(1) + 0.015#
4940     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4941     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4943     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4944     EndEntity
4945     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4946     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4947     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4949     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4951     doc.SketchManager.InsertSketch True
4952     Set feature = NewestFeature()
4953     Remember "0", feature
4954     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4957     doc.ClearSelection2 True
4958     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4960     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4962     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4963     Remember "1", feature
4964     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
4965     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4967     doc.ClearSelection2 True
4968     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4970     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4971     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4972     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4980     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4983     doc.ClearSelection2 True
4984     StartSketch "XY", Nothing, 0.0#
4985     p = LocalPoint(0.0#, 0.0#, 0.0#)
4986     q = p
4987     p(0) = p(0) - 0.01#
4988     p(1) = p(1) - 0.015#
4989     q(0) = q(0) + 0.01#
4990     q(1) = q(1) + 0.015#
4991     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4992     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4994     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4995     EndEntity
4996     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4997     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4998     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5000     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5002     doc.SketchManager.InsertSketch True
5003     Set feature = NewestFeature()
5004     Remember "0", feature
5005     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5008     doc.ClearSelection2 True
5009     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5011     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5013     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5014     Remember "1", feature
5015     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
5016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5018     doc.ClearSelection2 True
5019     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
5020     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5022     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
5023     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5024     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
5034     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5037     doc.ClearSelection2 True
5038     StartSketch "XY", Nothing, 0.0#
5039     p = LocalPoint(0.0#, 0.0#, 0.0#)
5040     q = p
5041     p(0) = p(0) - 0.01#
5042     p(1) = p(1) - 0.015#
5043     q(0) = q(0) + 0.01#
5044     q(1) = q(1) + 0.015#
5045     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5046     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5048     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5049     EndEntity
5050     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5051     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5052     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5054     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5056     doc.SketchManager.InsertSketch True
5057     Set feature = NewestFeature()
5058     Remember "0", feature
5059     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5062     doc.ClearSelection2 True
5063     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5065     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5067     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5068     Remember "1", feature
5069     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5072     doc.ClearSelection2 True
5073     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5074     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
5075     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5076     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5078     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5079     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5080     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5081     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5082     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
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
5127     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
5128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5130     doc.ClearSelection2 True
5131     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
5132     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
5133     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
5134     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
5136     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
5137     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
5138     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
5139     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
5140     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5148     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5151     doc.ClearSelection2 True
5152     StartSketch "XY", Nothing, 0.0#
5153     p = LocalPoint(0.0#, 0.0#, 0.0#)
5154     q = p
5155     p(0) = p(0) - 0.01#
5156     p(1) = p(1) - 0.015#
5157     q(0) = q(0) + 0.01#
5158     q(1) = q(1) + 0.015#
5159     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5160     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5162     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5163     EndEntity
5164     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5165     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5166     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5168     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5170     doc.SketchManager.InsertSketch True
5171     Set feature = NewestFeature()
5172     Remember "0", feature
5173     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5176     doc.ClearSelection2 True
5177     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5179     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5181     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5182     Remember "1", feature
5183     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5184     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5186     doc.ClearSelection2 True
5187     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5189     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
5190     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5191     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5199     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5202     doc.ClearSelection2 True
5203     StartSketch "XY", Nothing, 0.0#
5204     p = LocalPoint(0.0#, 0.0#, 0.0#)
5205     q = p
5206     p(0) = p(0) - 0.01#
5207     p(1) = p(1) - 0.015#
5208     q(0) = q(0) + 0.01#
5209     q(1) = q(1) + 0.015#
5210     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5211     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5213     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5214     EndEntity
5215     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5216     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5217     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5219     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5221     doc.SketchManager.InsertSketch True
5222     Set feature = NewestFeature()
5223     Remember "0", feature
5224     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5225     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5227     doc.ClearSelection2 True
5228     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5230     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5232     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5233     Remember "1", feature
5234     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5237     doc.ClearSelection2 True
5238     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5240     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5241     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5242     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5250     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5253     doc.ClearSelection2 True
5254     StartSketch "XY", Nothing, 0.0#
5255     p = LocalPoint(0.0#, 0.0#, 0.0#)
5256     q = p
5257     p(0) = p(0) - 0.01#
5258     p(1) = p(1) - 0.015#
5259     q(0) = q(0) + 0.01#
5260     q(1) = q(1) + 0.015#
5261     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5262     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5264     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5265     EndEntity
5266     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5267     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5268     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5270     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5272     doc.SketchManager.InsertSketch True
5273     Set feature = NewestFeature()
5274     Remember "0", feature
5275     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5278     doc.ClearSelection2 True
5279     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5281     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5283     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5284     Remember "1", feature
5285     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5286     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5288     doc.ClearSelection2 True
5289     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5290     If swMajor >= 34 Then
5291         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5293         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5296         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5298     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5299     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5307     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5308     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5310     doc.ClearSelection2 True
5311     StartSketch "XY", Nothing, 0.0#
5312     p = LocalPoint(0.0#, 0.0#, 0.0#)
5313     q = p
5314     p(0) = p(0) - 0.01#
5315     p(1) = p(1) - 0.015#
5316     q(0) = q(0) + 0.01#
5317     q(1) = q(1) + 0.015#
5318     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5319     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5321     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5322     EndEntity
5323     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5324     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5325     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5327     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5329     doc.SketchManager.InsertSketch True
5330     Set feature = NewestFeature()
5331     Remember "0", feature
5332     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5333     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5335     doc.ClearSelection2 True
5336     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5338     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5340     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5341     Remember "1", feature
5342     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5345     doc.ClearSelection2 True
5346     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5347     If swMajor >= 34 Then
5348         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5350         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5353         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5355     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5356     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5364     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5365     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5367     doc.ClearSelection2 True
5368     StartSketch "XY", Nothing, 0.0#
5369     p = LocalPoint(0.0#, 0.0#, 0.0#)
5370     q = p
5371     p(0) = p(0) - 0.01#
5372     p(1) = p(1) - 0.015#
5373     q(0) = q(0) + 0.01#
5374     q(1) = q(1) + 0.015#
5375     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5376     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5378     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5379     EndEntity
5380     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5381     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5382     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5384     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5386     doc.SketchManager.InsertSketch True
5387     Set feature = NewestFeature()
5388     Remember "0", feature
5389     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5392     doc.ClearSelection2 True
5393     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5395     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5397     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5398     Remember "1", feature
5399     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5400     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5402     doc.ClearSelection2 True
5403     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5404     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5405     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5413     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5414     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5416     doc.ClearSelection2 True
5417     StartSketch "XY", Nothing, 0.0#
5418     p = LocalPoint(0.0#, 0.0#, 0.0#)
5419     q = p
5420     p(0) = p(0) - 0.01#
5421     p(1) = p(1) - 0.015#
5422     q(0) = q(0) + 0.01#
5423     q(1) = q(1) + 0.015#
5424     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5425     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5427     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5428     EndEntity
5429     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5430     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5431     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5433     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5435     doc.SketchManager.InsertSketch True
5436     Set feature = NewestFeature()
5437     Remember "0", feature
5438     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5441     doc.ClearSelection2 True
5442     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5444     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5446     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5447     Remember "1", feature
5448     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5451     doc.ClearSelection2 True
5452     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5453     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5454     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5462     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5465     doc.ClearSelection2 True
5466     StartSketch "XY", Nothing, 0.0#
5467     p = LocalPoint(0.0#, 0.0#, 0.0#)
5468     q = p
5469     p(0) = p(0) - 0.01#
5470     p(1) = p(1) - 0.015#
5471     q(0) = q(0) + 0.01#
5472     q(1) = q(1) + 0.015#
5473     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5474     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5476     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5477     EndEntity
5478     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5479     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5480     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5482     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5484     doc.SketchManager.InsertSketch True
5485     Set feature = NewestFeature()
5486     Remember "0", feature
5487     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5490     doc.ClearSelection2 True
5491     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5493     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5495     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5496     Remember "1", feature
5497     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5498     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5500     doc.ClearSelection2 True
5501     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5503     doc.InsertFeatureShell 0.0015#, False
5504     Set feature = NewestFeature()
5505     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5507     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5508     Remember "2", feature
End Sub

Private Sub Build18()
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
5551     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5554     doc.ClearSelection2 True
5555     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5557     doc.InsertFeatureShell 0.002#, False
5558     Set feature = NewestFeature()
5559     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5561     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5562     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5573     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5574     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5576     doc.ClearSelection2 True
5577     StartSketch "XY", Nothing, 0.0#
5578     p = LocalPoint(0.0#, 0.0#, 0.0#)
5579     q = LocalPoint(0.06#, 0.04#, 0.0#)
5580     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5581     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5583     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5584     EndEntity
5585     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5586     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5587     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5589     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5591     doc.SketchManager.InsertSketch True
5592     Set feature = NewestFeature()
5593     Remember "0", feature
5594     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5595     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5597     doc.ClearSelection2 True
5598     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5600     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5602     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5603     Remember "1", feature
5604     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5607     doc.ClearSelection2 True
5608     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5609     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5611     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5612     Remember "hole", feature
5613     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5614     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5616     doc.ClearSelection2 True
5617     Set axis1 = WorldAxis(1, 0, 0)
5618     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5620     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5622     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5624     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5625     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5627     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5629     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5630     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5641     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5644     doc.ClearSelection2 True
5645     StartSketch "XY", Nothing, 0.0#
5646     p = LocalPoint(0.0#, 0.0#, 0.0#)
5647     q = LocalPoint(0.06#, 0.04#, 0.0#)
5648     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5649     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5651     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5652     EndEntity
5653     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5654     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5655     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5657     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5659     doc.SketchManager.InsertSketch True
5660     Set feature = NewestFeature()
5661     Remember "0", feature
5662     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5665     doc.ClearSelection2 True
5666     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5668     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5670     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5671     Remember "1", feature
5672     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5675     doc.ClearSelection2 True
5676     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5677     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5679     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5680     Remember "hole", feature
5681     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5684     doc.ClearSelection2 True
5685     Set axis1 = WorldAxis(1, 0, 0)
5686     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5688     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5690     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5692     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5693     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5695     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5697     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5698     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5707     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5710     doc.ClearSelection2 True
5711     StartSketch "XY", Nothing, 0.0#
5712     p = LocalPoint(0.0#, 0.0#, 0.0#)
5713     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5714     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5716     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5717     EndEntity
5718     Require segment, "Sketch entity creation failed"
5719     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5721     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5723     doc.SketchManager.InsertSketch True
5724     Set feature = NewestFeature()
5725     Remember "0", feature
5726     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5727     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5729     doc.ClearSelection2 True
5730     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5732     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5734     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5735     Remember "1", feature
5736     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5739     doc.ClearSelection2 True
5740     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5741     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5743     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5744     Remember "hole", feature
5745     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5748     doc.ClearSelection2 True
5749     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5751     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5753     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5754     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5756     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5758     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
5759     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5768     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5769     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5771     doc.ClearSelection2 True
5772     StartSketch "XY", Nothing, 0.0#
5773     p = LocalPoint(0.0#, 0.0#, 0.0#)
5774     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5775     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5777     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5778     EndEntity
5779     Require segment, "Sketch entity creation failed"
5780     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5782     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5784     doc.SketchManager.InsertSketch True
5785     Set feature = NewestFeature()
5786     Remember "0", feature
5787     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5790     doc.ClearSelection2 True
5791     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5793     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5795     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5796     Remember "1", feature
5797     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5800     doc.ClearSelection2 True
5801     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5802     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5804     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5805     Remember "hole", feature
5806     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5809     doc.ClearSelection2 True
5810     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5812     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5814     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5815     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5817     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5819     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
5820     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5828     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5831     doc.ClearSelection2 True
5832     StartSketch "XY", Nothing, 0.0#
5833     p = LocalPoint(0.0#, 0.0#, 0.0#)
5834     q = p
5835     p(0) = p(0) - 0.01#
5836     p(1) = p(1) - 0.015#
5837     q(0) = q(0) + 0.01#
5838     q(1) = q(1) + 0.015#
5839     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5840     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5842     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5843     EndEntity
5844     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5845     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5846     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5848     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5850     doc.SketchManager.InsertSketch True
5851     Set feature = NewestFeature()
5852     Remember "0", feature
5853     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5856     doc.ClearSelection2 True
5857     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5859     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5861     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5862     Remember "1", feature
5863     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5866     doc.ClearSelection2 True
5867     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5868     p = LocalPoint(0.0#, 0.015#, 0.005#)
5869     q = p
5870     p(0) = p(0) - 0.0025#
5871     p(1) = p(1) - 0.0025#
5872     q(0) = q(0) + 0.0025#
5873     q(1) = q(1) + 0.0025#
5874     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5875     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5877     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5878     EndEntity
5879     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5880     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5881     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5883     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5885     doc.SketchManager.InsertSketch True
5886     Set feature = NewestFeature()
5887     Remember "boss_profile", feature
5888     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5891     doc.ClearSelection2 True
5892     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5894     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5896     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5897     Remember "boss", feature
5898     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5901     doc.ClearSelection2 True
5902     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5904     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5906     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5907     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5909     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5911     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5912     Remember "4", feature
End Sub

Private Sub Build24()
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
5955     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5958     doc.ClearSelection2 True
5959     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5960     p = LocalPoint(0.0#, 0.015#, 0.005#)
5961     q = p
5962     p(0) = p(0) - 0.003#
5963     p(1) = p(1) - 0.0025#
5964     q(0) = q(0) + 0.003#
5965     q(1) = q(1) + 0.0025#
5966     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5967     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5969     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5970     EndEntity
5971     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5972     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5973     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5975     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5977     doc.SketchManager.InsertSketch True
5978     Set feature = NewestFeature()
5979     Remember "boss_profile", feature
5980     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5983     doc.ClearSelection2 True
5984     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5986     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5988     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5989     Remember "boss", feature
5990     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5991     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5993     doc.ClearSelection2 True
5994     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5996     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5998     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5999     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6001     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6003     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6004     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6013     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6016     doc.ClearSelection2 True
6017     StartSketch "XY", Nothing, 0.0#
6018     p = LocalPoint(0.0#, 0.0#, 0.0#)
6019     q = LocalPoint(0.03#, 0.0#, 0.0#)
6020     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6021     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6023     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6024     EndEntity
6025     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6027     segment.ConstructionGeometry = False
6028     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6029     p = LocalPoint(0.03#, 0.0#, 0.0#)
6030     q = LocalPoint(0.04#, 0.01#, 0.0#)
6031     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6032     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6033     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6035     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6036     EndEntity
6037     Require segment, "Sketch entity creation failed"
6038     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6039     p = LocalPoint(0.04#, 0.01#, 0.0#)
6040     q = LocalPoint(0.04#, 0.03#, 0.0#)
6041     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6042     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6044     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6045     EndEntity
6046     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6048     segment.ConstructionGeometry = False
6049     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6051     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6053     doc.SketchManager.InsertSketch True
6054     Set feature = NewestFeature()
6055     Remember "path", feature
6056     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6059     doc.ClearSelection2 True
6060     StartSketch "YZ", Nothing, 0.0#
6061     p = LocalPoint(0.0#, 0.0#, 0.0#)
6062     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
6063     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6065     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
6066     EndEntity
6067     Require segment, "Sketch entity creation failed"
6068     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6070     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6072     doc.SketchManager.InsertSketch True
6073     Set feature = NewestFeature()
6074     Remember "profile", feature
6075     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6076     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6078     doc.ClearSelection2 True
6079     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6081     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6082     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6084     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6086     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6087     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
6096     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
6097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6099     doc.ClearSelection2 True
6100     StartSketch "XY", Nothing, 0.0#
6101     p = LocalPoint(0.0#, 0.0#, 0.0#)
6102     q = LocalPoint(0.03#, 0.0#, 0.0#)
6103     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6104     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6106     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6107     EndEntity
6108     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6110     segment.ConstructionGeometry = False
6111     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6112     p = LocalPoint(0.03#, 0.0#, 0.0#)
6113     q = LocalPoint(0.04#, 0.01#, 0.0#)
6114     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
6115     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
6116     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
6118     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
6119     EndEntity
6120     Require segment, "Sketch entity creation failed"
6121     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
6122     p = LocalPoint(0.04#, 0.01#, 0.0#)
6123     q = LocalPoint(0.04#, 0.03#, 0.0#)
6124     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6125     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6127     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6128     EndEntity
6129     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6131     segment.ConstructionGeometry = False
6132     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6134     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6136     doc.SketchManager.InsertSketch True
6137     Set feature = NewestFeature()
6138     Remember "path", feature
6139     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6142     doc.ClearSelection2 True
6143     StartSketch "YZ", Nothing, 0.0#
6144     p = LocalPoint(0.0#, 0.0#, 0.0#)
6145     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6146     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6148     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6149     EndEntity
6150     Require segment, "Sketch entity creation failed"
6151     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6153     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6155     doc.SketchManager.InsertSketch True
6156     Set feature = NewestFeature()
6157     Remember "profile", feature
6158     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6159     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6161     doc.ClearSelection2 True
6162     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6164     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6165     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6167     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6169     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6170     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6179     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6182     doc.ClearSelection2 True
6183     StartSketch "XY", Nothing, 0.0#
6184     p = LocalPoint(0.0#, 0.0#, 0.0#)
6185     q = p
6186     p(0) = p(0) - 0.01#
6187     p(1) = p(1) - 0.01#
6188     q(0) = q(0) + 0.01#
6189     q(1) = q(1) + 0.01#
6190     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6191     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6193     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6194     EndEntity
6195     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6196     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6197     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6199     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6201     doc.SketchManager.InsertSketch True
6202     Set feature = NewestFeature()
6203     Remember "bottom", feature
6204     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
6205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6207     doc.ClearSelection2 True
6208     StartSketch "XY", Nothing, 0.03#
6209     p = LocalPoint(0.0#, 0.0#, 0.03#)
6210     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6211     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6213     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6214     EndEntity
6215     Require segment, "Sketch entity creation failed"
6216     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6218     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6220     doc.SketchManager.InsertSketch True
6221     Set feature = NewestFeature()
6222     Remember "top", feature
6223     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6226     doc.ClearSelection2 True
6227     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6229     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6230     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6232     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6234     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6235     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6244     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6247     doc.ClearSelection2 True
6248     StartSketch "XY", Nothing, 0.0#
6249     p = LocalPoint(0.0#, 0.0#, 0.0#)
6250     q = p
6251     p(0) = p(0) - 0.01#
6252     p(1) = p(1) - 0.01#
6253     q(0) = q(0) + 0.01#
6254     q(1) = q(1) + 0.01#
6255     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6256     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6258     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6259     EndEntity
6260     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6261     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6262     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6264     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6266     doc.SketchManager.InsertSketch True
6267     Set feature = NewestFeature()
6268     Remember "bottom", feature
6269     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6272     doc.ClearSelection2 True
6273     StartSketch "XY", Nothing, 0.04#
6274     p = LocalPoint(0.0#, 0.0#, 0.04#)
6275     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6276     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6278     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6279     EndEntity
6280     Require segment, "Sketch entity creation failed"
6281     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6283     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6285     doc.SketchManager.InsertSketch True
6286     Set feature = NewestFeature()
6287     Remember "top", feature
6288     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6291     doc.ClearSelection2 True
6292     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6294     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6295     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6297     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6299     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6300     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6309     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6312     doc.ClearSelection2 True
6313     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6315     Set feature = doc.FirstFeature()
6316     Remember "0", feature
6317     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6320     doc.ClearSelection2 True
6321     StartSketch "XY", Nothing, 0.0#
6322     p = LocalPoint(0.0#, 0.0#, 0.0#)
6323     q = p
6324     p(0) = p(0) - 0.01#
6325     p(1) = p(1) - 0.015#
6326     q(0) = q(0) + 0.01#
6327     q(1) = q(1) + 0.015#
6328     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6329     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6331     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6332     EndEntity
6333     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6334     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6335     Set widthDimension = lastDimension
6336     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6338     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6340     doc.SketchManager.InsertSketch True
6341     Set feature = NewestFeature()
6342     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6343     Set widthDimension = Nothing
6344     Remember "1", feature
6345     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6346     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6348     doc.ClearSelection2 True
6349     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6351     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6353     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6354     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6356     Set display = feature.GetFirstDisplayDimension()
6357     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6359     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6360     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6369     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6370     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6372     doc.ClearSelection2 True
6373     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6375     Set feature = doc.FirstFeature()
6376     Remember "0", feature
6377     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6378     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6380     doc.ClearSelection2 True
6381     StartSketch "XY", Nothing, 0.0#
6382     p = LocalPoint(0.0#, 0.0#, 0.0#)
6383     q = p
6384     p(0) = p(0) - 0.0125#
6385     p(1) = p(1) - 0.015#
6386     q(0) = q(0) + 0.0125#
6387     q(1) = q(1) + 0.015#
6388     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6389     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6391     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6392     EndEntity
6393     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6394     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6395     Set widthDimension = lastDimension
6396     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6398     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6400     doc.SketchManager.InsertSketch True
6401     Set feature = NewestFeature()
6402     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6403     Set widthDimension = Nothing
6404     Remember "1", feature
6405     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6408     doc.ClearSelection2 True
6409     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6411     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6413     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6414     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6416     Set display = feature.GetFirstDisplayDimension()
6417     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6419     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6420     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6427     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6430     doc.ClearSelection2 True
6431     StartSketch "XY", Nothing, 0.015#
6432     p = LocalPoint(0.0#, 0.0#, 0.015#)
6433     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6434     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6436     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6437     EndEntity
6438     Require segment, "Sketch entity creation failed"
6439     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6441     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6443     doc.SketchManager.InsertSketch True
6444     Set feature = NewestFeature()
6445     Remember "0", feature
6446     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6449     doc.ClearSelection2 True
6450     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6452     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6454     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6455     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6462     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6465     doc.ClearSelection2 True
6466     StartSketch "XY", Nothing, 0.02#
6467     p = LocalPoint(0.0#, 0.0#, 0.02#)
6468     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6469     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6471     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6472     EndEntity
6473     Require segment, "Sketch entity creation failed"
6474     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6476     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6478     doc.SketchManager.InsertSketch True
6479     Set feature = NewestFeature()
6480     Remember "0", feature
6481     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6482     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6484     doc.ClearSelection2 True
6485     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6487     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6489     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6490     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6498     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6501     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6503     doc.SketchManager.Insert3DSketch True
6504     p = Array(0.0#, 0.0#, 0.0#)
6505     q = Array(0.02#, 0.0#, 0.0#)
6506     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6507     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6509     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6510     EndEntity
6511     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6513     segment.ConstructionGeometry = False
6514     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6515     p = Array(0.02#, 0.0#, 0.0#)
6516     q = Array(0.02#, 0.02#, 0.01#)
6517     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6518     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6520     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6521     EndEntity
6522     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6524     segment.ConstructionGeometry = False
6525     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6527     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6529     doc.SketchManager.Insert3DSketch True
6530     Set feature = NewestFeature()
6531     Remember "path", feature
6532     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6535     doc.ClearSelection2 True
6536     StartSketch "YZ", Nothing, 0.0#
6537     p = LocalPoint(0.0#, 0.0#, 0.0#)
6538     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6539     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6541     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6542     EndEntity
6543     Require segment, "Sketch entity creation failed"
6544     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6546     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6548     doc.SketchManager.InsertSketch True
6549     Set feature = NewestFeature()
6550     Remember "profile", feature
6551     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6554     doc.ClearSelection2 True
6555     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6557     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6558     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6560     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6562     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6563     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6571     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6574     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6576     doc.SketchManager.Insert3DSketch True
6577     p = Array(0.0#, 0.0#, 0.0#)
6578     q = Array(0.02#, 0.0#, 0.0#)
6579     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6580     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6582     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6583     EndEntity
6584     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6586     segment.ConstructionGeometry = False
6587     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6588     p = Array(0.02#, 0.0#, 0.0#)
6589     q = Array(0.02#, 0.02#, 0.015#)
6590     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6591     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6593     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6594     EndEntity
6595     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6597     segment.ConstructionGeometry = False
6598     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6600     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6602     doc.SketchManager.Insert3DSketch True
6603     Set feature = NewestFeature()
6604     Remember "path", feature
6605     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6608     doc.ClearSelection2 True
6609     StartSketch "YZ", Nothing, 0.0#
6610     p = LocalPoint(0.0#, 0.0#, 0.0#)
6611     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6612     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6614     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6615     EndEntity
6616     Require segment, "Sketch entity creation failed"
6617     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6619     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6621     doc.SketchManager.InsertSketch True
6622     Set feature = NewestFeature()
6623     Remember "profile", feature
6624     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6627     doc.ClearSelection2 True
6628     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6630     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6631     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6633     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6635     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6636     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6645     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6648     doc.ClearSelection2 True
6649     StartSketch "XY", Nothing, 0.0#
6650     p = LocalPoint(0.0#, 0.0#, 0.0#)
6651     q = p
6652     p(0) = p(0) - 0.01#
6653     p(1) = p(1) - 0.015#
6654     q(0) = q(0) + 0.01#
6655     q(1) = q(1) + 0.015#
6656     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6657     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6659     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6660     EndEntity
6661     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6662     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6663     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6665     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6667     doc.SketchManager.InsertSketch True
6668     Set feature = NewestFeature()
6669     Remember "0", feature
6670     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6673     doc.ClearSelection2 True
6674     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6676     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6678     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6679     Remember "1", feature
6680     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6683     doc.ClearSelection2 True
6684     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6686     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6688     doc.GraphicsRedraw2
6689     Set feature = lastFeature
6690     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6699     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6702     doc.ClearSelection2 True
6703     StartSketch "XY", Nothing, 0.0#
6704     p = LocalPoint(0.0#, 0.0#, 0.0#)
6705     q = p
6706     p(0) = p(0) - 0.01#
6707     p(1) = p(1) - 0.015#
6708     q(0) = q(0) + 0.01#
6709     q(1) = q(1) + 0.015#
6710     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6711     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6713     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6714     EndEntity
6715     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6716     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6717     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6719     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6721     doc.SketchManager.InsertSketch True
6722     Set feature = NewestFeature()
6723     Remember "0", feature
6724     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6727     doc.ClearSelection2 True
6728     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6730     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6732     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6733     Remember "1", feature
6734     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6737     doc.ClearSelection2 True
6738     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6740     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6742     doc.GraphicsRedraw2
6743     Set feature = lastFeature
6744     Remember "2", feature
6745     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
6746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6748     doc.ClearSelection2 True
6749     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6751     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6753     doc.GraphicsRedraw2
6754     Set feature = lastFeature
6755     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6762     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6765     doc.ClearSelection2 True
6766     StartSketch "XY", Nothing, 0.0#
6767     p = LocalPoint(0.0#, 0.0#, 0.0#)
6768     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6769     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6771     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6772     EndEntity
6773     Require segment, "Sketch entity creation failed"
6774     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6776     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6778     doc.SketchManager.InsertSketch True
6779     Set feature = NewestFeature()
6780     Remember "0", feature
6781     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6782     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6784     doc.ClearSelection2 True
6785     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6787     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6789     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6790     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6798     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6801     doc.ClearSelection2 True
6802     StartSketch "XY", Nothing, 0.0#
6803     p = LocalPoint(0.0#, 0.0#, 0.0#)
6804     q = LocalPoint(0.1#, 0.06#, 0.0#)
6805     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6806     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6808     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6809     EndEntity
6810     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6811     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6812     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6814     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6816     doc.SketchManager.InsertSketch True
6817     Set feature = NewestFeature()
6818     Remember "0", feature
6819     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6820     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6822     doc.ClearSelection2 True
6823     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6824     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6832     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6835     doc.ClearSelection2 True
6836     StartSketch "XY", Nothing, 0.0#
6837     p = LocalPoint(0.0#, 0.0#, 0.0#)
6838     q = LocalPoint(0.1#, 0.06#, 0.0#)
6839     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6840     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6842     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6843     EndEntity
6844     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6845     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6846     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6848     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6850     doc.SketchManager.InsertSketch True
6851     Set feature = NewestFeature()
6852     Remember "0", feature
6853     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6856     doc.ClearSelection2 True
6857     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
6858     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6867     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6870     doc.ClearSelection2 True
6871     StartSketch "XY", Nothing, 0.0#
6872     p = LocalPoint(0.0#, 0.0#, 0.0#)
6873     q = LocalPoint(0.1#, 0.06#, 0.0#)
6874     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6875     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6877     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6878     EndEntity
6879     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6880     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6881     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6883     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6885     doc.SketchManager.InsertSketch True
6886     Set feature = NewestFeature()
6887     Remember "0", feature
6888     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6891     doc.ClearSelection2 True
6892     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6893     Remember "1", feature
6894     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6897     doc.ClearSelection2 True
6898     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6899     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6900     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6909     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6912     doc.ClearSelection2 True
6913     StartSketch "XY", Nothing, 0.0#
6914     p = LocalPoint(0.0#, 0.0#, 0.0#)
6915     q = LocalPoint(0.1#, 0.06#, 0.0#)
6916     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6917     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6919     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6920     EndEntity
6921     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6922     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6923     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6925     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6927     doc.SketchManager.InsertSketch True
6928     Set feature = NewestFeature()
6929     Remember "0", feature
6930     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6933     doc.ClearSelection2 True
6934     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6935     Remember "1", feature
6936     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6939     doc.ClearSelection2 True
6940     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6941     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6942     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6951     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6954     doc.ClearSelection2 True
6955     StartSketch "XY", Nothing, 0.0#
6956     p = LocalPoint(0.0#, 0.0#, 0.0#)
6957     q = LocalPoint(0.1#, 0.06#, 0.0#)
6958     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6959     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6961     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6962     EndEntity
6963     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6964     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6965     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6967     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6969     doc.SketchManager.InsertSketch True
6970     Set feature = NewestFeature()
6971     Remember "0", feature
6972     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6975     doc.ClearSelection2 True
6976     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6977     Remember "1", feature
6978     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6979     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6981     doc.ClearSelection2 True
6982     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6983     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6984     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6993     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6996     doc.ClearSelection2 True
6997     StartSketch "XY", Nothing, 0.0#
6998     p = LocalPoint(0.0#, 0.0#, 0.0#)
6999     q = LocalPoint(0.1#, 0.06#, 0.0#)
7000     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7001     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7003     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7004     EndEntity
7005     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7006     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7007     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7009     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7011     doc.SketchManager.InsertSketch True
7012     Set feature = NewestFeature()
7013     Remember "0", feature
7014     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7017     doc.ClearSelection2 True
7018     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7019     Remember "1", feature
7020     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7023     doc.ClearSelection2 True
7024     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7025     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7026     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7035     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7038     doc.ClearSelection2 True
7039     StartSketch "XY", Nothing, 0.0#
7040     p = LocalPoint(0.0#, 0.0#, 0.0#)
7041     q = LocalPoint(0.1#, 0.06#, 0.0#)
7042     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7043     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7045     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7046     EndEntity
7047     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7048     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7049     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7051     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7053     doc.SketchManager.InsertSketch True
7054     Set feature = NewestFeature()
7055     Remember "0", feature
7056     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7059     doc.ClearSelection2 True
7060     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7061     Remember "1", feature
7062     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7065     doc.ClearSelection2 True
7066     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7067     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
7068     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7078     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7081     doc.ClearSelection2 True
7082     StartSketch "XY", Nothing, 0.0#
7083     p = LocalPoint(0.0#, 0.0#, 0.0#)
7084     q = LocalPoint(0.1#, 0.06#, 0.0#)
7085     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7086     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7088     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7089     EndEntity
7090     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7091     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7092     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7094     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7096     doc.SketchManager.InsertSketch True
7097     Set feature = NewestFeature()
7098     Remember "0", feature
7099     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7102     doc.ClearSelection2 True
7103     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7104     Remember "1", feature
7105     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7106     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7108     doc.ClearSelection2 True
7109     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7110     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
7111     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7112     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
7122     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7125     doc.ClearSelection2 True
7126     StartSketch "XY", Nothing, 0.0#
7127     p = LocalPoint(0.0#, 0.0#, 0.0#)
7128     q = LocalPoint(0.1#, 0.06#, 0.0#)
7129     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7130     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7132     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7133     EndEntity
7134     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7135     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7136     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7138     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7140     doc.SketchManager.InsertSketch True
7141     Set feature = NewestFeature()
7142     Remember "0", feature
7143     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7144     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7146     doc.ClearSelection2 True
7147     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7148     Remember "1", feature
7149     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7152     doc.ClearSelection2 True
7153     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7154     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
7155     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7156     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7165     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7166     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7168     doc.ClearSelection2 True
7169     StartSketch "XY", Nothing, 0.0#
7170     p = LocalPoint(0.0#, 0.0#, 0.0#)
7171     q = LocalPoint(0.1#, 0.06#, 0.0#)
7172     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7173     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7175     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7176     EndEntity
7177     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7178     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7179     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7181     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7183     doc.SketchManager.InsertSketch True
7184     Set feature = NewestFeature()
7185     Remember "0", feature
7186     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7189     doc.ClearSelection2 True
7190     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7191     Remember "1", feature
7192     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7193     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7195     doc.ClearSelection2 True
7196     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7197     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
7198     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7211     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7214     doc.ClearSelection2 True
7215     StartSketch "XY", Nothing, 0.0#
7216     p = LocalPoint(0.0#, 0.0#, 0.0#)
7217     q = LocalPoint(0.1#, 0.06#, 0.0#)
7218     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7219     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7221     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7222     EndEntity
7223     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7224     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7225     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7227     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7229     doc.SketchManager.InsertSketch True
7230     Set feature = NewestFeature()
7231     Remember "0", feature
7232     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7235     doc.ClearSelection2 True
7236     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7237     Remember "1", feature
7238     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7239     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7241     doc.ClearSelection2 True
7242     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7243     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7244     Set flangeEdges(0) = segment
7245     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7246     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7247     Set flangeEdges(1) = segment
7248     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7249     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7250     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7251     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7260     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7263     doc.ClearSelection2 True
7264     StartSketch "XY", Nothing, 0.0#
7265     p = LocalPoint(0.0#, 0.0#, 0.0#)
7266     q = LocalPoint(0.1#, 0.06#, 0.0#)
7267     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7268     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7270     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7271     EndEntity
7272     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7273     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7274     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7276     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7278     doc.SketchManager.InsertSketch True
7279     Set feature = NewestFeature()
7280     Remember "0", feature
7281     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7284     doc.ClearSelection2 True
7285     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7286     Remember "1", feature
7287     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7290     doc.ClearSelection2 True
7291     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7292     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7293     Set flangeEdges(0) = segment
7294     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7295     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7296     Set flangeEdges(1) = segment
7297     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7298     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7299     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7300     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7309     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7312     doc.ClearSelection2 True
7313     StartSketch "XY", Nothing, 0.0#
7314     p = LocalPoint(0.0#, 0.0#, 0.0#)
7315     q = LocalPoint(0.1#, 0.06#, 0.0#)
7316     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7317     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7319     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7320     EndEntity
7321     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7322     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7323     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7325     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7327     doc.SketchManager.InsertSketch True
7328     Set feature = NewestFeature()
7329     Remember "0", feature
7330     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7333     doc.ClearSelection2 True
7334     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7335     Remember "1", feature
7336     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7339     doc.ClearSelection2 True
7340     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7341     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7342     Set flangeEdges(0) = segment
7343     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7344     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7345     Set flangeEdges(1) = segment
7346     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7347     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7348     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7349     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7358     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7361     doc.ClearSelection2 True
7362     StartSketch "XY", Nothing, 0.0#
7363     p = LocalPoint(0.0#, 0.0#, 0.0#)
7364     q = LocalPoint(0.1#, 0.06#, 0.0#)
7365     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7366     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7368     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7369     EndEntity
7370     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7371     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7372     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7374     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7376     doc.SketchManager.InsertSketch True
7377     Set feature = NewestFeature()
7378     Remember "0", feature
7379     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7382     doc.ClearSelection2 True
7383     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7384     Remember "1", feature
7385     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7388     doc.ClearSelection2 True
7389     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7390     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7391     Set flangeEdges(0) = segment
7392     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7393     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7394     Set flangeEdges(1) = segment
7395     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7396     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7397     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7398     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
7434     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7437     doc.ClearSelection2 True
7438     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7439     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7440     Set flangeEdges(0) = segment
7441     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7442     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7443     Set flangeEdges(1) = segment
7444     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7445     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7446     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7447     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7456     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7459     doc.ClearSelection2 True
7460     StartSketch "XY", Nothing, 0.0#
7461     p = LocalPoint(0.0#, 0.0#, 0.0#)
7462     q = LocalPoint(0.1#, 0.06#, 0.0#)
7463     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7464     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7466     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7467     EndEntity
7468     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7469     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7470     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7472     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7474     doc.SketchManager.InsertSketch True
7475     Set feature = NewestFeature()
7476     Remember "0", feature
7477     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7478     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7480     doc.ClearSelection2 True
7481     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7482     Remember "1", feature
7483     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7486     doc.ClearSelection2 True
7487     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7488     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7489     Set flangeEdges(0) = segment
7490     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7491     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7492     Set flangeEdges(1) = segment
7493     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7494     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7495     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7496     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7505     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7508     doc.ClearSelection2 True
7509     StartSketch "XY", Nothing, 0.0#
7510     p = LocalPoint(0.0#, 0.0#, 0.0#)
7511     q = LocalPoint(0.1#, 0.06#, 0.0#)
7512     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7513     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7515     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7516     EndEntity
7517     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7518     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7519     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7521     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7523     doc.SketchManager.InsertSketch True
7524     Set feature = NewestFeature()
7525     Remember "0", feature
7526     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7529     doc.ClearSelection2 True
7530     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7531     Remember "1", feature
7532     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7535     doc.ClearSelection2 True
7536     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7537     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7538     Remember "2", feature
7539     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7542     doc.ClearSelection2 True
7543     p = Array(0.05#, 0.06#, 0.022#)
7544     p(2) = FlangeTop(p(2), 2, 1)
7545     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1)
7546     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7555     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7558     doc.ClearSelection2 True
7559     StartSketch "XY", Nothing, 0.0#
7560     p = LocalPoint(0.0#, 0.0#, 0.0#)
7561     q = LocalPoint(0.1#, 0.06#, 0.0#)
7562     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7563     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7565     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7566     EndEntity
7567     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7568     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7569     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7571     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7573     doc.SketchManager.InsertSketch True
7574     Set feature = NewestFeature()
7575     Remember "0", feature
7576     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7579     doc.ClearSelection2 True
7580     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7581     Remember "1", feature
7582     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7585     doc.ClearSelection2 True
7586     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7587     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7588     Remember "2", feature
7589     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7592     doc.ClearSelection2 True
7593     p = Array(0.05#, 0.06#, 0.022#)
7594     p(2) = FlangeTop(p(2), 2, 1)
7595     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1)
7596     Remember "3", feature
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
7617     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7620     doc.ClearSelection2 True
7621     StartSketch "XY", Nothing, 0.0#
7622     p = LocalPoint(0.0#, 0.0#, 0.0#)
7623     q = LocalPoint(0.1#, 0.06#, 0.0#)
7624     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7625     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7627     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7628     EndEntity
7629     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7630     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7631     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7633     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7635     doc.SketchManager.InsertSketch True
7636     Set feature = NewestFeature()
7637     Remember "0", feature
7638     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7641     doc.ClearSelection2 True
7642     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7643     Remember "1", feature
7644     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7645     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7647     doc.ClearSelection2 True
7648     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7649     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7650     Remember "2", feature
7651     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7652     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7654     doc.ClearSelection2 True
7655     p = Array(0.05#, 0.06#, 0.022#)
7656     p(2) = FlangeTop(p(2), 2, 1)
7657     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1)
7658     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7667     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7670     doc.ClearSelection2 True
7671     StartSketch "XY", Nothing, 0.0#
7672     p = LocalPoint(0.0#, 0.0#, 0.0#)
7673     q = LocalPoint(0.1#, 0.06#, 0.0#)
7674     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7675     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7677     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7678     EndEntity
7679     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7680     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7681     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7683     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7685     doc.SketchManager.InsertSketch True
7686     Set feature = NewestFeature()
7687     Remember "0", feature
7688     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7691     doc.ClearSelection2 True
7692     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7693     Remember "1", feature
7694     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7695     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7697     doc.ClearSelection2 True
7698     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7699     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7700     Remember "2", feature
7701     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7704     doc.ClearSelection2 True
7705     p = Array(0.05#, 0.06#, 0.022#)
7706     p(2) = FlangeTop(p(2), 2, 1)
7707     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1)
7708     Remember "3", feature
End Sub

Private Sub Build62()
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
7744     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7747     doc.ClearSelection2 True
7748     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7749     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7750     Set flangeEdges(0) = segment
7751     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7752     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7753     Set flangeEdges(1) = segment
7754     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7755     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7756     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7757     Remember "2", feature
7758     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7761     doc.ClearSelection2 True
7762     Set feature = FoldedFlatPattern()
7763     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7772     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7775     doc.ClearSelection2 True
7776     StartSketch "XY", Nothing, 0.0#
7777     p = LocalPoint(0.0#, 0.0#, 0.0#)
7778     q = LocalPoint(0.1#, 0.06#, 0.0#)
7779     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7780     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7782     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7783     EndEntity
7784     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7785     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7786     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7788     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7790     doc.SketchManager.InsertSketch True
7791     Set feature = NewestFeature()
7792     Remember "0", feature
7793     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7796     doc.ClearSelection2 True
7797     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7798     Remember "1", feature
7799     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7802     doc.ClearSelection2 True
7803     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7804     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
7805     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7814     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7817     doc.ClearSelection2 True
7818     StartSketch "XY", Nothing, 0.0#
7819     p = LocalPoint(0.0#, 0.0#, 0.0#)
7820     q = LocalPoint(0.1#, 0.06#, 0.0#)
7821     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7822     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7824     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7825     EndEntity
7826     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7827     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7828     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7830     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7832     doc.SketchManager.InsertSketch True
7833     Set feature = NewestFeature()
7834     Remember "0", feature
7835     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7838     doc.ClearSelection2 True
7839     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7840     Remember "1", feature
7841     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7842     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7844     doc.ClearSelection2 True
7845     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7846     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7847     Remember "2", feature
End Sub

Private Sub Build65()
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
7883     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7886     doc.ClearSelection2 True
7887     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7888     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7889     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7898     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7901     doc.ClearSelection2 True
7902     StartSketch "XY", Nothing, 0.0#
7903     p = LocalPoint(0.0#, 0.0#, 0.0#)
7904     q = LocalPoint(0.1#, 0.06#, 0.0#)
7905     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7906     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7908     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7909     EndEntity
7910     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7911     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7912     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7914     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7916     doc.SketchManager.InsertSketch True
7917     Set feature = NewestFeature()
7918     Remember "0", feature
7919     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7922     doc.ClearSelection2 True
7923     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7924     Remember "1", feature
7925     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7928     doc.ClearSelection2 True
7929     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7930     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
7931     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7939     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7942     doc.ClearSelection2 True
7943     StartSketch "XY", Nothing, 0.0#
7944     p = LocalPoint(0.0#, 0.0#, 0.0#)
7945     q = LocalPoint(0.1#, 0.06#, 0.0#)
7946     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7947     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7949     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7950     EndEntity
7951     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7952     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7953     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7955     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7957     doc.SketchManager.InsertSketch True
7958     Set feature = NewestFeature()
7959     Remember "0", feature
7960     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7963     doc.ClearSelection2 True
7964     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7965     Remember "1", feature
7966     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7967     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7969     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7971     doc.ClearSelection2 True
7972     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7973     Set feature = BreakCornerFeature(0.003#)
7974     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7982     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7985     doc.ClearSelection2 True
7986     StartSketch "XY", Nothing, 0.0#
7987     p = LocalPoint(0.0#, 0.0#, 0.0#)
7988     q = LocalPoint(0.1#, 0.06#, 0.0#)
7989     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7990     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7992     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7993     EndEntity
7994     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7995     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7996     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7998     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8000     doc.SketchManager.InsertSketch True
8001     Set feature = NewestFeature()
8002     Remember "0", feature
8003     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8006     doc.ClearSelection2 True
8007     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8008     Remember "1", feature
8009     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8012     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8014     doc.ClearSelection2 True
8015     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
8016     Set feature = BreakCornerFeature(0.005#)
8017     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
8025     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8028     doc.ClearSelection2 True
8029     StartSketch "XY", Nothing, 0.0#
8030     p = LocalPoint(0.0#, 0.0#, 0.0#)
8031     q = LocalPoint(0.1#, 0.06#, 0.0#)
8032     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8033     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8035     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8036     EndEntity
8037     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8038     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8039     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8041     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8043     doc.SketchManager.InsertSketch True
8044     Set feature = NewestFeature()
8045     Remember "0", feature
8046     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8049     doc.ClearSelection2 True
8050     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8051     Remember "1", feature
8052     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8055     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
8057     doc.ClearSelection2 True
8058     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
8059     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
8060     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
8061     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
8062     Set feature = BreakCornerFeature(0.003#)
8063     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8072     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8073     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8075     doc.ClearSelection2 True
8076     StartSketch "XY", Nothing, 0.0#
8077     p = LocalPoint(0.0#, 0.0#, 0.0#)
8078     q = LocalPoint(0.1#, 0.06#, 0.0#)
8079     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8080     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8082     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8083     EndEntity
8084     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8085     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8086     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8088     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8090     doc.SketchManager.InsertSketch True
8091     Set feature = NewestFeature()
8092     Remember "0", feature
8093     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8094     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8096     doc.ClearSelection2 True
8097     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8098     Remember "1", feature
8099     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8102     doc.ClearSelection2 True
8103     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8104     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8106     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8107     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8118     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8121     doc.ClearSelection2 True
8122     StartSketch "XY", Nothing, 0.0#
8123     p = LocalPoint(0.0#, 0.0#, 0.0#)
8124     q = LocalPoint(0.1#, 0.06#, 0.0#)
8125     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8126     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8128     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8129     EndEntity
8130     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8131     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8132     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8134     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8136     doc.SketchManager.InsertSketch True
8137     Set feature = NewestFeature()
8138     Remember "0", feature
8139     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8142     doc.ClearSelection2 True
8143     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8144     Remember "1", feature
8145     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8148     doc.ClearSelection2 True
8149     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8150     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8152     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8153     Remember "hole", feature
8154     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8157     doc.ClearSelection2 True
8158     Set axis1 = WorldAxis(1, 0, 0)
8159     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8161     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8163     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8165     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8166     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8168     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8170     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8171     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8182     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8185     doc.ClearSelection2 True
8186     StartSketch "XY", Nothing, 0.0#
8187     p = LocalPoint(0.0#, 0.0#, 0.0#)
8188     q = LocalPoint(0.1#, 0.06#, 0.0#)
8189     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8190     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8192     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8193     EndEntity
8194     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8195     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8196     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8198     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8200     doc.SketchManager.InsertSketch True
8201     Set feature = NewestFeature()
8202     Remember "0", feature
8203     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8204     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8206     doc.ClearSelection2 True
8207     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8208     Remember "1", feature
8209     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8212     doc.ClearSelection2 True
8213     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8214     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8216     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8217     Remember "hole", feature
8218     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8221     doc.ClearSelection2 True
8222     Set axis1 = WorldAxis(1, 0, 0)
8223     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8225     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8227     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8229     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8230     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8232     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8234     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8235     Remember "pattern", feature
8236     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8237     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8239     doc.ClearSelection2 True
8240     Set feature = ReferencePlane("YZ", 0.05#)
8241     Remember "4", feature
8242     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8245     doc.ClearSelection2 True
8246     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8248     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8250     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8251     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8253     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8254     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8256     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8258     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8259     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8270     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8271     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8273     doc.ClearSelection2 True
8274     StartSketch "XY", Nothing, 0.0#
8275     p = LocalPoint(0.0#, 0.0#, 0.0#)
8276     q = LocalPoint(0.1#, 0.06#, 0.0#)
8277     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8278     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8280     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8281     EndEntity
8282     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8283     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8284     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8286     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8288     doc.SketchManager.InsertSketch True
8289     Set feature = NewestFeature()
8290     Remember "0", feature
8291     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8292     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8294     doc.ClearSelection2 True
8295     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8296     Remember "1", feature
8297     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8300     doc.ClearSelection2 True
8301     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8302     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8304     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8305     Remember "hole", feature
8306     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8309     doc.ClearSelection2 True
8310     Set axis1 = WorldAxis(1, 0, 0)
8311     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8313     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8315     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8317     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8318     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8320     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8322     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8323     Remember "pattern", feature
8324     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8327     doc.ClearSelection2 True
8328     Set feature = ReferencePlane("YZ", 0.05#)
8329     Remember "4", feature
8330     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8333     doc.ClearSelection2 True
8334     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8336     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8338     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8339     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8341     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8342     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8344     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8346     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8347     Remember "5", feature
8348     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8349     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8351     doc.ClearSelection2 True
8352     Set feature = FoldedFlatPattern()
8353     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8359     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8362     doc.ClearSelection2 True
8363     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8364     Set feature = InsertComponent("P01a", "block", transform, True)
8365     Remember "0", feature
8366     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8367     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8369     doc.ClearSelection2 True
8370     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8371     Set feature = InsertComponent("P02a", "ring", transform, False)
8372     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
8378     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8381     doc.ClearSelection2 True
8382     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8383     Set feature = InsertComponent("P01a", "block", transform, True)
8384     Remember "0", feature
8385     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8386     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8388     doc.ClearSelection2 True
8389     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8390     Set feature = InsertComponent("P02a", "ring", transform, False)
8391     Remember "1", feature
8392     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8393     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8395     doc.ClearSelection2 True
8396     Set feature = components("block")
8397     Ground feature, False
8398     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8404     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8407     doc.ClearSelection2 True
8408     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8409     Set feature = InsertComponent("P01a", "block", transform, True)
8410     Remember "0", feature
8411     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8414     doc.ClearSelection2 True
8415     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8416     Set feature = InsertComponent("P02a", "ring", transform, False)
8417     Remember "1", feature
8418     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8419     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8421     doc.ClearSelection2 True
8422     Set feature = components("ring")
8423     Ground feature, True
8424     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8430     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8431     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8433     doc.ClearSelection2 True
8434     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8435     Set feature = InsertComponent("P01a", "block", transform, True)
8436     Remember "0", feature
8437     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8440     doc.ClearSelection2 True
8441     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8442     Set feature = InsertComponent("P02a", "ring", transform, False)
8443     Remember "1", feature
8444     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8447     doc.ClearSelection2 True
8448     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8450     feature.Visible = 0
8451     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8457     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8458     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8460     doc.ClearSelection2 True
8461     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8462     Set feature = InsertComponent("P01a", "block", transform, True)
8463     Remember "0", feature
8464     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8467     doc.ClearSelection2 True
8468     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8469     Set feature = InsertComponent("P02a", "ring", transform, False)
8470     Remember "1", feature
8471     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8474     doc.ClearSelection2 True
8475     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8477     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8478     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8484     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8487     doc.ClearSelection2 True
8488     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8489     Set feature = InsertComponent("P01a", "block", transform, True)
8490     Remember "0", feature
8491     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8492     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8494     doc.ClearSelection2 True
8495     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8496     Set feature = InsertComponent("P02a", "ring", transform, False)
8497     Remember "1", feature
8498     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8499     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8501     doc.ClearSelection2 True
8502     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8504     doc.ClearSelection2 True
8505     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8506     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8507     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8508     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8514     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8517     doc.ClearSelection2 True
8518     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8519     Set feature = InsertComponent("P01a", "block", transform, True)
8520     Remember "0", feature
8521     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8524     doc.ClearSelection2 True
8525     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8526     Set feature = InsertComponent("P02a", "ring", transform, False)
8527     Remember "1", feature
8528     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8531     doc.ClearSelection2 True
8532     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8534     doc.ClearSelection2 True
8535     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8536     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8537     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8538     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
8544     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8545     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8547     doc.ClearSelection2 True
8548     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8549     Set feature = InsertComponent("P01a", "block", transform, True)
8550     Remember "0", feature
8551     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8554     doc.ClearSelection2 True
8555     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8556     Set feature = InsertComponent("P02a", "ring", transform, False)
8557     Remember "1", feature
8558     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8561     doc.ClearSelection2 True
8562     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8564     doc.ClearSelection2 True
8565     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8566     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8567     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8568     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8574     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8575     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8577     doc.ClearSelection2 True
8578     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8579     Set feature = InsertComponent("P01a", "block", transform, True)
8580     Remember "0", feature
8581     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8584     doc.ClearSelection2 True
8585     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8586     Set feature = InsertComponent("P02a", "ring", transform, False)
8587     Remember "1", feature
8588     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8591     doc.ClearSelection2 True
8592     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8594     doc.ClearSelection2 True
8595     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8596     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8597     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8598     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8604     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8607     doc.ClearSelection2 True
8608     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8609     Set feature = InsertComponent("P01a", "block", transform, True)
8610     Remember "0", feature
8611     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8614     doc.ClearSelection2 True
8615     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8616     Set feature = InsertComponent("P02a", "ring", transform, False)
8617     Remember "1", feature
8618     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8621     doc.ClearSelection2 True
8622     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8624     doc.ClearSelection2 True
8625     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8626     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8627     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8628     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
8634     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8637     doc.ClearSelection2 True
8638     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8639     Set feature = InsertComponent("P01a", "block", transform, True)
8640     Remember "0", feature
8641     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8642     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8644     doc.ClearSelection2 True
8645     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8646     Set feature = InsertComponent("P02a", "ring", transform, False)
8647     Remember "1", feature
8648     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8651     doc.ClearSelection2 True
8652     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8654     doc.ClearSelection2 True
8655     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8656     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8657     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
8658     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
8664     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8667     doc.ClearSelection2 True
8668     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8669     Set feature = InsertComponent("P03a", "P03a", transform, True)
8670     Remember "0", feature
8671     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8672     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8674     doc.ClearSelection2 True
8675     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8676     Set feature = InsertComponent("P16a", "P16a", transform, False)
8677     Remember "1", feature
8678     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8679     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8681     doc.ClearSelection2 True
8682     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8684     doc.ClearSelection2 True
8685     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8686     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8687     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8688     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8690     doc.ClearSelection2 True
8691     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8692     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8693     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8694     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
8700     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8703     doc.ClearSelection2 True
8704     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8705     Set feature = InsertComponent("P03a", "P03a", transform, True)
8706     Remember "0", feature
8707     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8710     doc.ClearSelection2 True
8711     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8712     Set feature = InsertComponent("P16a", "P16a", transform, False)
8713     Remember "1", feature
8714     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8717     doc.ClearSelection2 True
8718     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8720     doc.ClearSelection2 True
8721     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8722     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8723     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8724     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8726     doc.ClearSelection2 True
8727     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8728     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8729     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8730     Remember "2", feature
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
8742     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8745     doc.ClearSelection2 True
8746     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8747     Set feature = InsertComponent("P01a", "P01a", transform, True)
8748     Remember "0", feature
8749     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8752     doc.ClearSelection2 True
8753     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8754     Set feature = InsertComponent("P16a", "P16a", transform, False)
8755     Remember "1", feature
8756     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8759     doc.ClearSelection2 True
8760     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8761     tangentTry = 0
8762     tangentAlign = 1
8763     tangentLog = ""
8764     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8766         doc.ClearSelection2 True
8767         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8768         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8769         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8770         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
8771         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8772         If tangentOk Then Exit Do
8773         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
8774         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8776         doc.EditUndo2 1
8777         tangentAlign = 1 - tangentAlign
8778         tangentTry = tangentTry + 1
    Loop
8780     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8781     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8782     Remember "2", feature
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
8794     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8795     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8797     doc.ClearSelection2 True
8798     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8799     Set feature = InsertComponent("P01a", "P01a", transform, True)
8800     Remember "0", feature
8801     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8804     doc.ClearSelection2 True
8805     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8806     Set feature = InsertComponent("P16a", "P16a", transform, False)
8807     Remember "1", feature
8808     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8811     doc.ClearSelection2 True
8812     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8813     tangentTry = 0
8814     tangentAlign = 0
8815     tangentLog = ""
8816     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8818         doc.ClearSelection2 True
8819         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8820         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8821         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8822         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
8823         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8824         If tangentOk Then Exit Do
8825         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
8826         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8828         doc.EditUndo2 1
8829         tangentAlign = 1 - tangentAlign
8830         tangentTry = tangentTry + 1
    Loop
8832     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8833     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8834     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
8857     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8860     doc.ClearSelection2 True
8861     Set axis1 = WorldAxis(1, 0, 0)
8862     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8864     doc.ClearSelection2 True
8865     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8867     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8869     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8871     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8873     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8875     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8877     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8878     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8887     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8890     doc.ClearSelection2 True
8891     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8892     Set feature = InsertComponent("P01a", "block", transform, True)
8893     Remember "0", feature
8894     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8897     doc.ClearSelection2 True
8898     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8899     Set feature = InsertComponent("P02a", "ring", transform, False)
8900     Remember "1", feature
8901     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8904     doc.ClearSelection2 True
8905     Set axis1 = WorldAxis(1, 0, 0)
8906     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8908     doc.ClearSelection2 True
8909     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8911     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8913     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8915     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8917     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8919     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8921     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8922     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
8928     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8931     doc.ClearSelection2 True
8932     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8933     Set feature = InsertComponent("P01a", "block", transform, True)
8934     Remember "0", feature
8935     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8938     doc.ClearSelection2 True
8939     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8940     Set feature = InsertComponent("P02a", "ring", transform, False)
8941     Remember "1", feature
8942     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8945     doc.ClearSelection2 True
8946     AddConfigurationState "second", Array("ring"), "master"
8947     Set feature = lastFeature
8948     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
8954     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8957     doc.ClearSelection2 True
8958     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8959     Set feature = InsertComponent("P01a", "block", transform, True)
8960     Remember "0", feature
8961     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8964     doc.ClearSelection2 True
8965     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8966     Set feature = InsertComponent("P02a", "ring", transform, False)
8967     Remember "1", feature
8968     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8971     doc.ClearSelection2 True
8972     AddConfigurationState "second", Array("ring"), "second"
8973     Set feature = lastFeature
8974     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
8980     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8983     doc.ClearSelection2 True
8984     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8985     Set feature = InsertComponent("P01a", "block", transform, True)
8986     Remember "0", feature
8987     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8990     doc.ClearSelection2 True
8991     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8992     Set feature = InsertComponent("P02a", "ring", transform, False)
8993     Remember "1", feature
8994     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8997     doc.ClearSelection2 True
8998     AddDisplayStateState "View1", Array("ring"), "Default"
8999     Set feature = lastFeature
9000     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
9006     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9009     doc.ClearSelection2 True
9010     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9011     Set feature = InsertComponent("P01a", "block", transform, True)
9012     Remember "0", feature
9013     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9016     doc.ClearSelection2 True
9017     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9018     Set feature = InsertComponent("P02a", "ring", transform, False)
9019     Remember "1", feature
9020     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
9021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9023     doc.ClearSelection2 True
9024     AddDisplayStateState "View1", Array("ring"), "View1"
9025     Set feature = lastFeature
9026     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9033     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9034     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9036     doc.ClearSelection2 True
9037     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9038     Set feature = InsertComponent("P01a", "block", transform, True)
9039     Remember "0", feature
9040     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9041     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9043     doc.ClearSelection2 True
9044     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9045     Set feature = InsertComponent("P02a", "ring", transform, False)
9046     Remember "1", feature
9047     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9048     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9050     doc.ClearSelection2 True
9051     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9053     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9055     doc.GraphicsRedraw2
9056     Set feature = lastFeature
9057     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
9064     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9065     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9067     doc.ClearSelection2 True
9068     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
9069     Set feature = InsertComponent("P01a", "block", transform, True)
9070     Remember "0", feature
9071     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
9072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9074     doc.ClearSelection2 True
9075     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
9076     Set feature = InsertComponent("P02a", "ring", transform, False)
9077     Remember "1", feature
9078     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
9079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9081     doc.ClearSelection2 True
9082     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
9084     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
9086     doc.GraphicsRedraw2
9087     Set feature = lastFeature
9088     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9095     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9098     doc.ClearSelection2 True
9099     StartSketch "XZ", Nothing, 0.0#
9100     p = LocalPoint(0.0#, 0.0#, 0.0#)
9101     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9102     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9104     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9105     EndEntity
9106     Require segment, "Sketch entity creation failed"
9107     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9109     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9111     doc.SketchManager.InsertSketch True
9112     Set feature = NewestFeature()
9113     Remember "axis_circle", feature
9114     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9117     doc.ClearSelection2 True
9118     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9119     Remember "curve", feature
9120     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9123     doc.ClearSelection2 True
9124     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9125     Remember "profile_plane", feature
9126     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9129     doc.ClearSelection2 True
9130     StartSketchOnFeature Ref("profile_plane")
9131     p = LocalPoint(0.01#, 0.0#, 0.0#)
9132     ProfileCentre p
9133     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9134     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9136     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9137     EndEntity
9138     Require segment, "Sketch entity creation failed"
9139     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9140     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9142     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9144     doc.SketchManager.InsertSketch True
9145     Set feature = NewestFeature()
9146     Remember "profile", feature
9147     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9150     doc.ClearSelection2 True
9151     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9153     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9154     Set feature = Ref("curve")
9155     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9157     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9158     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9165     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9166     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9168     doc.ClearSelection2 True
9169     StartSketch "XZ", Nothing, 0.0#
9170     p = LocalPoint(0.0#, 0.0#, 0.0#)
9171     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9172     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9174     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9175     EndEntity
9176     Require segment, "Sketch entity creation failed"
9177     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9179     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9181     doc.SketchManager.InsertSketch True
9182     Set feature = NewestFeature()
9183     Remember "axis_circle", feature
9184     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9187     doc.ClearSelection2 True
9188     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9189     Remember "curve", feature
9190     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9191     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9193     doc.ClearSelection2 True
9194     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9195     Remember "profile_plane", feature
9196     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9197     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9199     doc.ClearSelection2 True
9200     StartSketchOnFeature Ref("profile_plane")
9201     p = LocalPoint(0.01#, 0.0#, 0.0#)
9202     ProfileCentre p
9203     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9204     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9206     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9207     EndEntity
9208     Require segment, "Sketch entity creation failed"
9209     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9210     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9212     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9214     doc.SketchManager.InsertSketch True
9215     Set feature = NewestFeature()
9216     Remember "profile", feature
9217     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9220     doc.ClearSelection2 True
9221     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9223     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9224     Set feature = Ref("curve")
9225     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9227     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9228     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9235     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9238     doc.ClearSelection2 True
9239     StartSketch "XZ", Nothing, 0.0#
9240     p = LocalPoint(0.0#, 0.0#, 0.0#)
9241     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9242     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9244     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9245     EndEntity
9246     Require segment, "Sketch entity creation failed"
9247     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9249     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9251     doc.SketchManager.InsertSketch True
9252     Set feature = NewestFeature()
9253     Remember "axis_circle", feature
9254     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9257     doc.ClearSelection2 True
9258     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9259     Remember "curve", feature
9260     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9261     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9263     doc.ClearSelection2 True
9264     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9265     Remember "profile_plane", feature
9266     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9267     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9269     doc.ClearSelection2 True
9270     StartSketchOnFeature Ref("profile_plane")
9271     p = LocalPoint(0.01#, 0.0#, 0.0#)
9272     ProfileCentre p
9273     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9274     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9276     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9277     EndEntity
9278     Require segment, "Sketch entity creation failed"
9279     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9280     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9282     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9284     doc.SketchManager.InsertSketch True
9285     Set feature = NewestFeature()
9286     Remember "profile", feature
9287     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9290     doc.ClearSelection2 True
9291     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9293     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9294     Set feature = Ref("curve")
9295     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9297     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9298     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9305     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9308     doc.ClearSelection2 True
9309     StartSketch "XZ", Nothing, 0.0#
9310     p = LocalPoint(0.0#, 0.0#, 0.0#)
9311     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9312     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9314     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9315     EndEntity
9316     Require segment, "Sketch entity creation failed"
9317     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9319     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9321     doc.SketchManager.InsertSketch True
9322     Set feature = NewestFeature()
9323     Remember "axis_circle", feature
9324     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9325     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9327     doc.ClearSelection2 True
9328     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9329     Remember "curve", feature
9330     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9331     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9333     doc.ClearSelection2 True
9334     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9335     Remember "profile_plane", feature
9336     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9339     doc.ClearSelection2 True
9340     StartSketchOnFeature Ref("profile_plane")
9341     p = LocalPoint(0.01#, 0.0#, 0.0#)
9342     ProfileCentre p
9343     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9344     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9346     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9347     EndEntity
9348     Require segment, "Sketch entity creation failed"
9349     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9350     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9352     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9354     doc.SketchManager.InsertSketch True
9355     Set feature = NewestFeature()
9356     Remember "profile", feature
9357     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9360     doc.ClearSelection2 True
9361     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9363     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9364     Set feature = Ref("curve")
9365     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9367     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9368     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9375     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9378     doc.ClearSelection2 True
9379     StartSketch "XZ", Nothing, 0.0#
9380     p = LocalPoint(0.0#, 0.0#, 0.0#)
9381     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9382     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9384     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9385     EndEntity
9386     Require segment, "Sketch entity creation failed"
9387     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9389     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9391     doc.SketchManager.InsertSketch True
9392     Set feature = NewestFeature()
9393     Remember "axis_circle", feature
9394     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9397     doc.ClearSelection2 True
9398     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9399     Remember "curve", feature
9400     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9403     doc.ClearSelection2 True
9404     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9405     Remember "profile_plane", feature
9406     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9409     doc.ClearSelection2 True
9410     StartSketchOnFeature Ref("profile_plane")
9411     p = LocalPoint(0.01#, 0.0#, 0.0#)
9412     ProfileCentre p
9413     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9414     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9416     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9417     EndEntity
9418     Require segment, "Sketch entity creation failed"
9419     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9420     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9422     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9424     doc.SketchManager.InsertSketch True
9425     Set feature = NewestFeature()
9426     Remember "profile", feature
9427     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9430     doc.ClearSelection2 True
9431     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9433     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9434     Set feature = Ref("curve")
9435     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9437     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9438     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9445     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9446     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9448     doc.ClearSelection2 True
9449     StartSketch "XZ", Nothing, 0.0#
9450     p = LocalPoint(0.0#, 0.0#, 0.0#)
9451     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9452     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9454     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9455     EndEntity
9456     Require segment, "Sketch entity creation failed"
9457     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9459     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9461     doc.SketchManager.InsertSketch True
9462     Set feature = NewestFeature()
9463     Remember "axis_circle", feature
9464     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9467     doc.ClearSelection2 True
9468     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9469     Remember "curve", feature
9470     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9473     doc.ClearSelection2 True
9474     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9475     Remember "profile_plane", feature
9476     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9479     doc.ClearSelection2 True
9480     StartSketchOnFeature Ref("profile_plane")
9481     p = LocalPoint(0.01#, 0.0#, 0.0#)
9482     ProfileCentre p
9483     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9484     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9486     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9487     EndEntity
9488     Require segment, "Sketch entity creation failed"
9489     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9490     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9492     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9494     doc.SketchManager.InsertSketch True
9495     Set feature = NewestFeature()
9496     Remember "profile", feature
9497     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9498     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9500     doc.ClearSelection2 True
9501     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9503     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9504     Set feature = Ref("curve")
9505     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9507     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9508     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9515     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9518     doc.ClearSelection2 True
9519     StartSketch "XZ", Nothing, 0.0#
9520     p = LocalPoint(0.0#, 0.0#, 0.0#)
9521     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9522     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9524     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9525     EndEntity
9526     Require segment, "Sketch entity creation failed"
9527     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9529     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9531     doc.SketchManager.InsertSketch True
9532     Set feature = NewestFeature()
9533     Remember "axis_circle", feature
9534     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
9535     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9537     doc.ClearSelection2 True
9538     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9539     Remember "curve", feature
9540     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9543     doc.ClearSelection2 True
9544     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9545     Remember "profile_plane", feature
9546     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9547     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9549     doc.ClearSelection2 True
9550     StartSketchOnFeature Ref("profile_plane")
9551     p = LocalPoint(0.01#, 0.0#, 0.0#)
9552     ProfileCentre p
9553     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9554     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9556     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9557     EndEntity
9558     Require segment, "Sketch entity creation failed"
9559     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9560     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9562     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9564     doc.SketchManager.InsertSketch True
9565     Set feature = NewestFeature()
9566     Remember "profile", feature
9567     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9570     doc.ClearSelection2 True
9571     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9573     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9574     Set feature = Ref("curve")
9575     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9577     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9578     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9585     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9586     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9588     doc.ClearSelection2 True
9589     StartSketch "XZ", Nothing, 0.0#
9590     p = LocalPoint(0.0#, 0.0#, 0.0#)
9591     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9592     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9594     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9595     EndEntity
9596     Require segment, "Sketch entity creation failed"
9597     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9599     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9601     doc.SketchManager.InsertSketch True
9602     Set feature = NewestFeature()
9603     Remember "axis_circle", feature
9604     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9607     doc.ClearSelection2 True
9608     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
9609     Remember "curve", feature
9610     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9613     doc.ClearSelection2 True
9614     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9615     Remember "profile_plane", feature
9616     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9619     doc.ClearSelection2 True
9620     StartSketchOnFeature Ref("profile_plane")
9621     p = LocalPoint(0.01#, 0.0#, 0.0#)
9622     ProfileCentre p
9623     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9624     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9626     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9627     EndEntity
9628     Require segment, "Sketch entity creation failed"
9629     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9630     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9632     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9634     doc.SketchManager.InsertSketch True
9635     Set feature = NewestFeature()
9636     Remember "profile", feature
9637     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9640     doc.ClearSelection2 True
9641     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9643     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9644     Set feature = Ref("curve")
9645     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9647     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9648     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9657     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9660     doc.ClearSelection2 True
9661     StartSketch "XZ", Nothing, 0.0#
9662     p = LocalPoint(0.0#, 0.0#, 0.0#)
9663     q = LocalPoint(0.04#, 0.0#, 0.0#)
9664     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9665     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9667     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9668     EndEntity
9669     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9671     segment.ConstructionGeometry = False
9672     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9673     p = LocalPoint(0.04#, 0.0#, 0.0#)
9674     q = LocalPoint(0.04#, 0.0#, 0.005#)
9675     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9676     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9678     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9679     EndEntity
9680     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9682     segment.ConstructionGeometry = False
9683     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9684     p = LocalPoint(0.04#, 0.0#, 0.005#)
9685     q = LocalPoint(0.005#, 0.0#, 0.005#)
9686     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9687     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9689     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9690     EndEntity
9691     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9693     segment.ConstructionGeometry = False
9694     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9695     p = LocalPoint(0.005#, 0.0#, 0.005#)
9696     q = LocalPoint(0.005#, 0.0#, 0.03#)
9697     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9698     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9700     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9701     EndEntity
9702     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9704     segment.ConstructionGeometry = False
9705     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9706     p = LocalPoint(0.005#, 0.0#, 0.03#)
9707     q = LocalPoint(0.0#, 0.0#, 0.03#)
9708     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9709     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9711     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9712     EndEntity
9713     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9715     segment.ConstructionGeometry = False
9716     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9717     p = LocalPoint(0.0#, 0.0#, 0.03#)
9718     q = LocalPoint(0.0#, 0.0#, 0.0#)
9719     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9720     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9722     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9723     EndEntity
9724     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9726     segment.ConstructionGeometry = False
9727     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9729     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9731     doc.SketchManager.InsertSketch True
9732     Set feature = NewestFeature()
9733     Remember "0", feature
9734     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9737     doc.ClearSelection2 True
9738     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9740     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9742     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9743     Remember "1", feature
9744     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9747     doc.ClearSelection2 True
9748     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
9749     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9751     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9752     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
9757     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
9758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9760     doc.ClearSelection2 True
9761     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
9762     Set feature = doc
9763     Remember "0", feature
End Sub
