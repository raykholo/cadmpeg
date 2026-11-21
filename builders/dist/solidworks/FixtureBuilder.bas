Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.22.5 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.22.5"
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
Private Const swHemPositionTypeInside As Long = 1
Private Const swBreakCornerTypeFillet As Long = 1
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
110     On Error GoTo Fatal
111     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
113     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
115     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
116     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
118     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
120     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
121     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
123     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
125     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
126     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
128     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
130     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
131     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
133     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
135     revision = app.RevisionNumber()
136     pieces = Split(revision, ".")
137     swMajor = CLng(pieces(0))
138     version = CStr(CLng(pieces(0)) + 1992)
139     build = "0"
140     If UBound(pieces) > 0 Then
141         build = pieces(1)
142         For i = 2 To UBound(pieces)
143             build = build & "-" & pieces(i)
        Next i
    End If
146     target = OUTPUT_FOLDER
147     Set fs = CreateObject("Scripting.FileSystemObject")
148     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
151         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
153         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
156     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
158     folder = fs.BuildPath(target, root)
159     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
161     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
162         attempt = attempt + 1
163         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
165         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
168     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
170     oldStep = app.GetUserPreferenceIntegerValue(78)
171     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
173     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
174     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
176     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
177     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
178     For i = 0 To 99 - 1
179         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
181     Set shellApp = CreateObject("WScript.Shell")
182     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
186     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
187     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
188     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
191     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
192     On Error Resume Next
193     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
194     Resume Cleanup
Cleanup:
196     On Error Resume Next
197     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
199     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
200     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
201     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
203     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
204     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
205     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
207     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
208     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
209     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
211     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
212     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
213     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
215     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
216     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
217     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
227     On Error GoTo Failed
228     Set doc = Nothing
229     Set loadedDocs = Nothing
230     started = Timer
231     identity = DesignId(index)
232     currentIdentity = identity
233     Set mitigations = CreateObject("Scripting.Dictionary")
234     Set primaryFailures = CreateObject("Scripting.Dictionary")
235     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
236     matrixLogged = False
237     drivenCount = 0
238     Set widthDimension = Nothing
239     apiInputs = "": callInputs = ""
240     stepLabel = identity & ": preflight"
241     status = "failed"
242     files = "[]"
243     currentFolder = folder
244     message = Unsupported(index)
245     If Len(message) = 0 Then message = MissingDependency(index, folder)
246     If Len(message) = 0 Then message = VersionGate(index, major)
247     If major < 26 Then message = "needs SolidWorks 2018+"
248     If Len(message) > 0 Then
249         status = "not_scripted"
250         GoTo Finished
    End If
252     Set refs = CreateObject("Scripting.Dictionary")
253     Set components = CreateObject("Scripting.Dictionary")
254     Set stateChecks = New Collection
255     Set loadedDocs = New Collection
256     Set lastFeature = Nothing
257     If IsDrawing(index) Then
258         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
260         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
262         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
263         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
264         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
266         loadedDocs.Add model.GetTitle()
    Else
268         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
271     Set doc = app.NewDocument(template, 0, 0#, 0#)
272     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
274     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
276     oldFeatureErrors = doc.ShowFeatureErrorDialog
277     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
279     doc.ShowFeatureErrorDialog = False
280     BuildDesign index
281     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
283         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
285     VerifyEquations
286     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
287     Set fs = CreateObject("Scripting.FileSystemObject")
288     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
289     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
290     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
292     SaveFile fs.BuildPath(folder, native)
293     If IsDrawing(index) Then
294         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
296         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
298         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
300         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
303     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
305         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
307         app.CloseDoc doc.GetTitle()
308         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
310         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
312     status = "ok"
313     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
314     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
317     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
318     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
319     status = "failed"
320     files = "[]"
321     Resume Finished
Finished:
323     On Error GoTo ReportFailed
324     priorRows = resultRows
325     If Len(priorRows) > 0 Then priorRows = priorRows & ","
326     GoSub PersistRow
327     On Error GoTo CleanupFailed
328     EndEntity
329     If status <> "ok" Then
330         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
332         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
334         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
336         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
338         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
340         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
342     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
344         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
346         app.CloseDoc doc.GetTitle()
    End If
348     Set doc = Nothing
349     If Not loadedDocs Is Nothing Then
350         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
352             app.CloseDoc CStr(title)
        Next title
    End If
355     Set loadedDocs = Nothing
356     On Error GoTo ReportFailed
357     GoSub PersistRow
358     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
359     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
362     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
363     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
364     status = "failed"
365     files = "[]"
366     GoSub PersistRow
367     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
370     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
372     elapsed = Timer - started
373     If elapsed < 0 Then elapsed = elapsed + 86400#
374     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
378     resultRows = priorRows & resultRow
379     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
380     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
386     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
387     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
392     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
394     TryTopologySelect = topology.Select4(appendSelection, data)
395     Exit Function
Failed:
397     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
402     If swMajor < 34 And Not always Then Exit Sub
403     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
404     mitigations(itemName) = mitigations(itemName) + 1
405     If primaryFailed Then
406         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
407         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
408         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
414     For Each itemName In mitigations.Keys
415         If Len(entries) > 0 Then entries = entries & " "
416         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
417         If primaryFailures.Exists(itemName) Then
418             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
421     If Len(entries) = 0 Then entries = "none"
422     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
427     For Each itemName In mitigations.Keys
428         If Len(entries) > 0 Then entries = entries & ","
429         counts = "{""count"":" & CStr(mitigations(itemName))
430         If primaryFailures.Exists(itemName) Then
431             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
433         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
435     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
440     channel = FreeFile
441     Open folder & "\FixtureBuilder.log" For Append As #channel
442     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
445     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
450     Set fs = CreateObject("Scripting.FileSystemObject")
451     If Len(tried) > 0 Then tried = tried & "; "
452     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
454     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
461     Set fs = CreateObject("Scripting.FileSystemObject")
462     Select Case kind
        Case "part"
464             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
466             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
468             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
470     If Len(override) > 0 Then
471         candidate = TryTemplate(override, tried)
472         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
475     defaultTemplate = app.GetUserPreferenceStringValue(preference)
476     If Len(defaultTemplate) > 0 Then
477         candidate = TryTemplate(defaultTemplate, tried)
478         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
481     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
483     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
485     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
487     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
489     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
491     extension = fs.GetExtensionName(filename)
492     For Each folder In Split(folders, ";")
493         folder = Trim$(CStr(folder))
494         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
496             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
497             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
499             match = fs.BuildPath(folder, "*." & extension)
500             If Len(tried) > 0 Then tried = tried & "; "
501             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
503             If fs.FolderExists(folder) Then
504                 match = Dir$(match)
505                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
507                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
508                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
509                     match = Dir$()
                Loop
            End If
        End If
    Next folder
514     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
518     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
524     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
525     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
531     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
533     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
535     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
537     Set manager = doc.Extension.CustomPropertyManager("")
538     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
540         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
542         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
545     configs = doc.GetConfigurationNames()
546     If Not IsEmpty(configs) Then
547         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
549             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
550             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
552                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
554                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
562     text = Replace(text, "\", "\\")
563     text = Replace(text, Chr$(34), "\" & Chr$(34))
564     text = Replace(text, vbCr, "\r")
565     text = Replace(text, vbLf, "\n")
566     text = Replace(text, vbTab, "\t")
567     For code = 0 To 31
568         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
570     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
575     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
576     Set regex = CreateObject("VBScript.RegExp")
577     regex.Global = True
578     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
579     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
584     Set stream = CreateObject("ADODB.Stream")
585     stream.Type = 2
586     stream.Charset = "utf-8"
587     stream.Open
588     stream.WriteText text
589     stream.Position = 0
590     stream.Type = 1
591     stream.Position = 3
592     Set binaryStream = CreateObject("ADODB.Stream")
593     binaryStream.Type = 1
594     binaryStream.Open
595     stream.CopyTo binaryStream
596     binaryStream.SaveToFile path, 2
597     binaryStream.Close
598     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
602     If itemName = "last" Then
603         Set Ref = lastFeature
    Else
605         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
610     Require feature, "Feature API returned no feature"
611     Set lastFeature = feature
612     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
614     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
618     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
622     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
628     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
630     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
632     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
635     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
637     If TypeOf entity Is SldWorks.SketchSegment Then
638         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
640         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
642         Set topology = entity
643         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
647             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
648             selected = TryTopologySelect(topology, appendSelection, data)
649             afterSelect = before
650             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
652                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
653                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
654                 If Select4Grew(appendSelection, before, afterSelect) Then
655                     RecordMitigation "select4-false-but-selected", True
656                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
657                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
662             selected = topology.Select4(appendSelection, data)
        End If
664         If Not selected Then
665             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
666             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
668             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
669                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
671             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
679     If appendSelection Then
680         Select4Grew = (after = before + 1)
    Else
682         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
691     If Not appendSelection Then Exit Function
692     RecordMitigation "multiselect2-append-count", True
693     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
694     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
695     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
696     If after <> before + 1 Then Exit Function
697     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
698     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
704     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
705     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
706     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
707     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
714     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
716     bodies = PartDocument(doc).GetBodies2(0, False)
717     If Not IsEmpty(bodies) Then
718         For Each body In bodies
719             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
721                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
724                 entities = body.GetEdges()
            End If
726             If Not IsEmpty(entities) Then
727                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
729                     closeFlag = entity.GetClosestPointOn(x, y, z)
730                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
731                     matches = False
732                     If distance <= 0.0000001 ^ 2 Then
733                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
735                             normal = entity.Normal
736                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
739                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
741                             tangent = curve.Evaluate2(closeFlag(3), 1)
742                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
743                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
746                     If matches Then
747                         count = count + 1
748                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
754     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
760     doc.ClearSelection2 True
761     If Not face Is Nothing Then
762         sketchPlane = "face"
763         Pick face, False, 0
    Else
765         sketchPlane = plane
766         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
768         Set feature = doc.FirstFeature()
769         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
771             If feature.GetTypeName2() = "RefPlane" Then
772                 If count = wanted Then Exit Do
773                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
776             Set feature = feature.GetNextFeature()
        Loop
778         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
780         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
781         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
783             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
784             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
786             doc.ClearSelection2 True
787             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
789             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
793     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
795     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
800     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
802     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
803     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
804     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
806     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
808     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
809     Require active, "Assembly activation failed"
810     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
812     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
813     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
815     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
816     Set components(itemName) = component
817     Ground component, grounded
818     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
823     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
825     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
826     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
828         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
831         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
837     Set assemblyDoc = doc
838     On Error GoTo Failed
839     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
841     Set doc = component.GetModelDoc2()
842     Require doc, "Component model is not loaded"
843     Set entity = Geom(kind, x, y, z, nx, ny, nz)
844     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
846     Set ComponentGeom = component.GetCorrespondingEntity(entity)
847     Require ComponentGeom, "Component entity mapping failed"
848     Exit Function
Failed:
850     message = "(line " & CStr(Erl) & "): " & Err.Description
851     Set doc = assemblyDoc
852     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long
    stepLabel = currentIdentity & ": AddMate5"
858     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
860     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & ")"
861     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
871     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
873     bodies = PartDocument(doc).GetBodies2(0, False)
874     If Not IsEmpty(bodies) Then
875         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
877             entities = body.GetFaces()
878             If Not IsEmpty(entities) Then
879                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
881                     closeFlag = entity.GetClosestPointOn(x, y, z)
882                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
884                         Set surface = entity.GetSurface()
885                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
887                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
889                                 params = surface.CylinderParams
890                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
891                                 If length > 0 Then
892                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
893                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
894                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
895                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
896                                     If size > 0.000000001 Then
897                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
898                                             count = count + 1
899                                             Set CylinderFace = entity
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
910     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
915     Set assemblyDoc = doc
916     On Error GoTo Failed
917     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
919     Set doc = component.GetModelDoc2()
920     Require doc, "Component model is not loaded"
921     Set entity = CylinderFace(x, y, z, nx, ny, nz)
922     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
924     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
925     Require ComponentCylinderGeom, "Component entity mapping failed"
926     Exit Function
Failed:
928     message = "(line " & CStr(Erl) & "): " & Err.Description
929     Set doc = assemblyDoc
930     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
939     box = component.GetBox(False, False)
940     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
941     If nx <> 0 Then
942         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
944         index = 1: sign = ny: plane = py
    Else
946         index = 2: sign = nz: plane = pz
    End If
948     a = sign * (box(index) - plane)
949     b = sign * (box(index + 3) - plane)
950     low = a: high = b
951     If b < a Then
952         low = b: high = a
    End If
954     centre = (low + high) / 2
955     If wantOutside Then
956         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
958         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
960     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
967     Set surface = entity.GetSurface()
968     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
970     params = surface.CylinderParams
971     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
972     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
977     For Each item In values
978         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
984     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
986     For Each key In components.Keys
987         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
989         map(CStr(key)) = CStr(component.Name2)
    Next key
991     Set ComponentInstances = map
End Function

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1000     Set configManager = doc.ConfigurationManager
1001     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1003     existing = doc.GetConfigurationNames()
1004     If Not IsEmpty(existing) Then
1005         For Each item In existing
1006             If Len(names) > 0 Then names = names & ", "
1007             names = names & CStr(item)
1008             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1012     Set config = configManager.ActiveConfiguration
1013     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1015     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1018     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1019     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1021     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1023     If config.Name <> configName Then
1024         RecordMitigation "configuration-activate-after-add", True, True
    stepLabel = currentIdentity & ": ShowConfiguration2"
1026         If Not doc.ShowConfiguration2(configName) Then Err.Raise 5, , "Cannot activate the new configuration " & configName & " (active: " & config.Name & ")"
1027         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1029     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1032         instance = CStr(components(CStr(item)).Name2)
1033         statuses = ""
1034         For attempt = 0 To 1
1035             If attempt = 1 Then
1036                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1038                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1041             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1043             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1044             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1045             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1047             status = component.SetSuppression2(0)
1048             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1049             If status = swSuppressionChangeOk Then
1050                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1051                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1052                 Exit For
            End If
        Next attempt
1055         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1057     wanted = master
1058     If requestedActive <> "master" Then wanted = configName
    stepLabel = currentIdentity & ": ShowConfiguration2"
1060     If Not doc.ShowConfiguration2(wanted) Then Err.Raise 5, , "Cannot activate configuration " & wanted & " (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1062     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1064     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1065     Set entry = CreateObject("Scripting.Dictionary")
1066     entry("kind") = "configuration"
1067     entry("master") = master
1068     entry("name") = configName
1069     entry("active") = wanted
1070     entry("targets") = targets
1071     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1073     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1081     Set configManager = doc.ConfigurationManager
1082     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1084     Set config = configManager.ActiveConfiguration
1085     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1087     states = config.GetDisplayStates()
1088     If Not IsEmpty(states) Then
1089         For Each item In states
1090             If Len(names) > 0 Then names = names & ", "
1091             names = names & CStr(item)
1092             defaultState = CStr(item)
1093             count = count + 1
        Next item
    End If
1096     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1097     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1099     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1101     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1102     For Each item In targets
1103         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1105         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1107         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1109             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1111             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1113             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1114             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1117     wanted = defaultState
1118     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1120     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1121     Set entry = CreateObject("Scripting.Dictionary")
1122     entry("kind") = "display_state"
1123     entry("default") = defaultState
1124     entry("name") = stateName
1125     entry("active") = wanted
1126     entry("targets") = targets
1127     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1129     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1134     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1136     everyComponent = AssemblyDocument(model).GetComponents(True)
1137     If Not IsEmpty(everyComponent) Then
1138         For Each item In everyComponent
1139             Set component = item
    stepLabel = currentIdentity & ": Name2"
1141             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1144     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1152     existing = model.GetConfigurationNames()
1153     For Each item In existing
1154         If Len(names) > 0 Then names = names & ", "
1155         names = names & CStr(item)
1156         count = count + 1
1157         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1159     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1161     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1163     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1165     active = config.Name
1166     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1167     Set instanceMap = entry("components")
1168     For Each item In existing
    stepLabel = currentIdentity & ": ShowConfiguration2"
1170         If Not model.ShowConfiguration2(CStr(item)) Then Err.Raise 5, , "Cannot activate saved configuration " & CStr(item)
1171         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1173         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1175             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1176             Set component = parts(CStr(instanceMap(label)))
1177             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1179             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
    stepLabel = currentIdentity & ": ShowConfiguration2"
1183     If Not model.ShowConfiguration2(active) Then Err.Raise 5, , "Cannot reactivate saved configuration " & active
1184     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1189     Set parts = SavedComponents(model)
1190     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1192     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1194         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1195         Set component = parts(CStr(instanceMap(label)))
1196         expected = swComponentVisible
1197         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1199         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1207     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1209     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1211     states = config.GetDisplayStates()
1212     For Each item In states
1213         If Len(names) > 0 Then names = names & ", "
1214         names = names & CStr(item)
1215         count = count + 1
1216         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1218     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1220     CheckVisibility model, entry, CStr(entry("active"))
1221     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1223         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1224         CheckVisibility model, entry, CStr(item)
    Next item
1226     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1233     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1234     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1235     Require model, "The saved assembly could not be reopened to read its states back"
1236     On Error GoTo Failed
1237     For Each entry In stateChecks
1238         If Len(report) > 0 Then report = report & "; "
1239         If CStr(entry("kind")) = "configuration" Then
1240             report = report & ReadBackConfiguration(model, entry)
        Else
1242             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1246     app.CloseDoc model.GetTitle()
1247     CheckSavedStates = "saved file read back: " & report
1248     Exit Function
Failed:
1250     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1252     app.CloseDoc model.GetTitle()
1253     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1258     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1260     Set feature = doc.FirstFeature()
1261     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1263         If feature.GetTypeName2() = "RefPlane" Then
1264             If count = wanted Then Exit Do
1265             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1268         Set feature = feature.GetNextFeature()
    Loop
1270     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1272     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1274     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1275     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1277         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1278         Require feature, "Reference plane failed"
1279         Set feature = NewestFeature()
    End If
1281     Require feature, "Reference plane failed"
1282     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1288     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1290     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1292     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1293     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1295     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1297     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1299     doc.ClearSelection2 True
1300     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1302     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1303     Set WorldAxis = NewestFeature()
1304     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1310     Set vertex = edge.GetStartVertex()
1311     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1313     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1315     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1316     For i = 0 To 1
1317         Set vertex = vertices(i)
1318         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1320         point = vertex.GetPoint()
1321         If PointDistance(point, startPoint) <= 0.0000001 Then
1322             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1324             radii(i) = endRadius
        Else
1326             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1329     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1330     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1334     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1340     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1341     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1343     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1348     ReDim result(LBound(values) To UBound(values))
1349     For i = LBound(values) To UBound(values)
1350         result(i) = CDbl(values(i))
    Next i
1352     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1357     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1359     Set point = app.GetMathUtility().CreatePoint(coordinates)
1360     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1362     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1364     Set point = point.MultiplyTransform(sketchTransform)
1365     Require point, "Math point transform failed"
1366     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1369         values = point.ArrayData
1370         RecordMitigation "arraydata-copy-always"
1371         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1372             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1374             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1378         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1389     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1390     matrix = TransformValues(sketchTransform)
1391     If Not MatrixUsable(matrix) Then Exit Function
1392     localValues = MatrixPoint(matrix, x, y, z)
1393     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1394     RecordMitigation "localpoint-arraydata-mismatch"
1395     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1398     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1407     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1408     If planar Then
1409         mapped = PlaneMap(x, y, z)
1410         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1411             RecoverLocalPoint = mapped
1412             Exit Function
        End If
    End If
1415     RecordMitigation "localpoint-zero-detected"
1416     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1417     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1418     If Not matrixLogged Then
1419         If IsArray(matrix) Then
1420             note = note & " matrix=" & NumberList(matrix)
        Else
1422             note = note & " matrix=unavailable"
        End If
1424         matrixLogged = True
    End If
1426     If MatrixUsable(matrix) Then
1427         localValues = MatrixPoint(matrix, x, y, z)
1428         If planar Then
1429             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1430                 RecordMitigation "localpoint-matrix-mismatch"
1431                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1432                 localValues = Empty
            End If
        End If
1435         If IsArray(localValues) Then
1436             RecordMitigation "localpoint-matrix"
1437             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1438             RecoverLocalPoint = localValues
1439             Exit Function
        End If
    End If
1442     If planar Then
1443         RecordMitigation "localpoint-planemap"
1444         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1445         RecoverLocalPoint = mapped
1446         Exit Function
    End If
1448     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1449     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1455     On Error GoTo Failed
1456     TransformValues = sketchTransform.ArrayData
1457     Exit Function
Failed:
1459     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1465     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1475     If Not IsArray(matrix) Then Exit Function
1476     first = LBound(matrix)
1477     If UBound(matrix) - first < 12 Then Exit Function
1478     For i = 0 To 12
1479         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1481     For i = 0 To 2
1482         For j = 0 To 2
1483             dot = 0#
1484             For k = 0 To 2
1485                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1487             expected = 0#
1488             If i = j Then expected = 1#
1489             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1492     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1498     first = LBound(matrix)
1499     scaleFactor = CDbl(matrix(first + 12))
1500     For j = 0 To 2
1501         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1503     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1508     For i = LBound(values) To UBound(values)
1509         If i > LBound(values) Then text = text & ","
1510         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1512     NumberList = text
End Function

Private Sub BeginEntity()
1516     If swMajor < 34 Then Exit Sub
1517     oldAddToDB = doc.SketchManager.AddToDB
1518     entityModeSaved = True
1519     doc.SketchManager.AddToDB = True
1520     RecordMitigation "addtodb-always"
1521     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1525     If Not entityModeSaved Then Exit Sub
1526     doc.SketchManager.AddToDB = oldAddToDB
1527     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1533     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1535     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1537     Set display = doc.AddDimension2(x, y, z)
1538     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1540     Set value = display.GetDimension2(0)
1541     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1543     value.SystemValue = size
1544     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
1551     Set equations = doc.GetEquationMgr()
1552     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
1554     index = equations.Add2(equations.GetCount(), text, True)
1555     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
1561     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
1563     text = """" & target.FullName & """ = " & rightSide
1564     AddEquation text
1565     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
1566     Set drivenDimensions(drivenCount) = target
1567     drivenExpected(drivenCount) = expected
1568     drivenLabels(drivenCount) = label & ": " & text
1569     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
1574     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
1576         measured = drivenDimensions(i).SystemValue
1577         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1585     Set feature = doc.FeatureByPositionReverse(0)
1586     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1588         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1590     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1596     Set feature = doc.FirstFeature()
1597     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1599         If feature.GetTypeName2() = wanted Then
1600             Set FindFeature = feature
1601             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1604         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1610     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1611     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1617     bodies = SolidBodies()
1618     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1620         properties = body.GetMassProperties(1#)
1621         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1623     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1630     direction(axisIndex) = side
1631     bodies = SolidBodies()
1632     first = True
1633     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1635         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1636         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1641         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1642         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1648     measured = MeasuredVolume()
1649     tolerance = 0.0001 * Abs(expected)
1650     If tolerance < 0.05 Then tolerance = 0.05
1651     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1652     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1657     measured = MeasuredExtreme(axisIndex, side)
1658     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1659     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1660     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1665     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1666     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1667     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1672     Set feature = FindFeature("SheetMetal")
1673     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1675     Set sheetData = feature.GetDefinition()
1676     Require sheetData, "Sheet-Metal feature data unavailable"
1677     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1682             Set allowance = sheetData.GetCustomBendAllowance()
1683             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1685             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1687             measured = allowance.KFactor
    End Select
1689     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1690     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1694     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1695     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
1701     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1703         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1704         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1706         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1708         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
1711     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1713     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
1714     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
1724     baseRoute = ""
1725     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
1726     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1727     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1729     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
1730     If Not feature Is Nothing Then
1731         baseRoute = "insert"
1732         Set BaseFlangeFeature = feature
1733         Exit Function
    End If
1735     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
1739     RecordMitigation "baseflange-doc-example", True, True
1740     PrepareBaseFlange profileFeature, kFactor, False
1741     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1743     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
1744     If Not feature Is Nothing Then
1745         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
1747         Set sheet = FindFeature("SheetMetal")
1748         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
1750         Set sheetData = sheet.GetDefinition()
1751         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1753         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
1755         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1757         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
1759         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1761         sheetData.ReleaseSelectionAccess
1762         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
1763         baseRoute = "insert"
1764         Set BaseFlangeFeature = feature
1765         Exit Function
    End If
1767     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
1769     RecordMitigation "baseflange-featuredata", True, True
1770     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1771     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1773     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
1774     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
1776     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
1778     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
1781     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
1783         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
1785         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
1788         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
1791     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
1793     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
1795     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1797     Set feature = doc.FeatureManager.CreateFeature(baseData)
1798     If Not feature Is Nothing Then
1799         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
1800         baseRoute = "featuredata"
1801         Set BaseFlangeFeature = feature
1802         Exit Function
    End If
1804     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
1805     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
1811     Set flange = FindFeature("SMBaseFlange")
1812     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
1814     Set baseFlangeData = flange.GetDefinition()
1815     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1817     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
1818     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
1820         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
1822         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
1825         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
1827         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
1830     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1832     baseFlangeData.ReleaseSelectionAccess
1833     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
1834     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
1839     near = MeasuredExtreme(axisIndex, -side)
1840     far = MeasuredExtreme(axisIndex, side)
1841     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
1842         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
1844         BaseFlangeSide = "wrong"
    Else
1846         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
1851     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
1856     doc.EditUndo2 1
1857     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
1866     Set profileFeature = lastFeature
1867     Require profileFeature, "Base flange profileFeature sketch missing"
1868     origin = planeOffset * 1000#
1869     depth = thickness * 1000#
    ' Step 0: the recipe's side.
1871     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
1872     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1873     If verdict = "other" Then BaseFlangeRefuse near, far, origin
1874     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
1876         RecordMitigation "baseflange-thicken-reverse", True, True
1877         BaseFlangeUndo
1878         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
1879         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1880         If verdict = "ok" Then
1881             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
1883             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
1886             RecordMitigation "baseflange-reverse-direction", True, True
1887             BaseFlangeUndo
1888             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
1889             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1890             If verdict = "ok" Then
1891                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
1893                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
1896                 RecordMitigation "baseflange-modify-reverse", True, True
1897                 BaseFlangeUndo
1898                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
1899                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1900                 For Each member In Array("ReverseThickness", "ReverseDirection")
1901                     If verdict = "ok" Then Exit For
1902                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
1903                     FlipBuiltBaseFlange CStr(member), tried
1904                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1905                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
1906                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
1907                         FlipBuiltBaseFlange CStr(member), tried
1908                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
1911                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
1912                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
1916     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
1917     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
1926     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
1928     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
1929     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
1931     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1933     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
1935     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1937     Set profileSketch = doc.SketchManager.ActiveSketch
1938     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1940     matrix = TransformValues(profileSketch.ModelToSketchTransform)
1941     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
1942     If IsArray(spanStart) Then
1943         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
1944         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
1945         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
1949         doc.ClearSelection2 True
1950         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
1952         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
1954         segments = profileSketch.GetSketchSegments()
1955         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
1956         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
1958         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
1960         Set endPoint = profileLine.GetEndPoint2()
1961         Require startPoint, "Converted flange edge has no start point"
1962         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
1964         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
1966         pb = Array(endPoint.X, endPoint.Y, 0#)
1967         count = 4
    End If
1969     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
1970     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
1971     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
1972     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
1973     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
1974     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
1975     For i = 0 To count - 2
1976         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
1977         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1979         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
1980         EndEntity
1981         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
1984     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1986     doc.SketchManager.InsertSketch True
1987     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
1991     Set flangeEdges(0) = edge
1992     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
1993     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2001     ReDim edges(count - 1)
2002     ReDim sketches(count - 1)
2003     For i = 0 To count - 1
2004         Set edges(i) = flangeEdges(i)
2005         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2008     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2009     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2010     edgeList = edges
2011     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2013     result = flangeData.AddEdges(edgeList, sketchList)
2014     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2016     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2018     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2020     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2022     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2024     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2026     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2028     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2030     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2032     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2034     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2035     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2037         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2039         flangeData.UseReliefRatio = (reliefMode = 1)
2040         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2042             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2045             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2047             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2051     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2052     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2054     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2055     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2057     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2058     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2059         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2061     Set FlangeFeature = feature
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Variant, cornerItem As Object, reliefError As Long, index As Long
2070     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2072     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2074     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2075     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2077     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2079     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2080     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2081     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2082     For index = LBound(corners) To UBound(corners)
2083         Set cornerItem = corners(index)
2084         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2086             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2088             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2090             cornerItem.SlotWidth = sizeValue
        End If
    Next index
2093     For index = 0 To UBound(corners) - LBound(corners)
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2095         reliefError = cornerData.GetCornerAtIndex(index, holder)
2096         If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2097         Set cornerItem = holder
2098         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": SlotLength"
2100             If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
        End If
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2104     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2105     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2106     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2116     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2118     b = edge.GetEndVertex().GetPoint()
2119     length = PointDistance(a, b)
2120     If kind = "width" Then
2121         If PointDistance(corner, b) < 0.000000001 Then
2122             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2124             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2126         startAt = firstValue: endAt = firstValue + secondValue
    Else
2128         k = 0
2129         For i = 1 To 2
2130             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2132         If b(k) < a(k) Then
2133             swap = a: a = b: b = swap
        End If
2135         startAt = firstValue: endAt = length - secondValue
    End If
2137     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2138     For i = 0 To 2
2139         unit(i) = (b(i) - a(i)) / length
2140         startPoint(i) = a(i) + unit(i) * startAt
2141         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2143     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2150     first = LBound(matrix)
2151     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2152     length = Sqr(du * du + dv * dv)
2153     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2154     nu = -dv / length: nv = du / length
2155     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2156     If component * side < 0 Then
2157         nu = -nu: nv = -nv: component = -component
    End If
2159     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2160     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long) As Object
    ' Point and lengths in metres. A hem folded away from the requested side is
    ' deleted once and rebuilt with Reverse; the side is measured, not assumed.
    Dim feature As Object, attempt As Long, reverseSide As Boolean, before As Double, grew As Boolean
2167     before = MeasuredExtreme(hemAxis, 1)
2168     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2170         doc.ClearSelection2 True
2171         Pick Geom("edge", x, y, z, dx, dy, dz), False, 0
2172         callInputs = "Type=" & CStr(hemType) & " Position=Inside Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap))
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2174         Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2175         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
2176         grew = MeasuredExtreme(hemAxis, 1) > before + 0.001
2177         If grew = (hemSide > 0) Then Exit For
2178         If attempt = 1 Then Err.Raise 5, , "Hem folded away from the requested side with both Reverse values (" & callInputs & ")"
2179         RecordMitigation "hem-reverse-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2181         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2183         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side hem selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2185         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the hem folded the wrong way"
2186         reverseSide = True
    Next attempt
2188     If reverseSide Then fallbackSuccesses("hem-reverse-retry") = fallbackSuccesses("hem-reverse-retry") + 1
    stepLabel = currentIdentity & ": GetTypeName2"
2190     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2191     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2196     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2197     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2198         RecordMitigation "hem-edge-at-flange-top", False, True
2199         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2204     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation
    ' (row-vector convention), cross-checked against the z row. Only the axis is used.
    Dim matrix As Variant, i As Long, first As Long, columnAxis As Long, rowAxis As Long, columnBest As Double, rowBest As Double
    stepLabel = currentIdentity & ": ArrayData"
2212     matrix = view.ModelToViewTransform.ArrayData
2213     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2214     first = LBound(matrix)
2215     columnBest = -1#
2216     rowBest = -1#
2217     For i = 0 To 2
2218         If Abs(CDbl(matrix(first + 3 * i + 2))) > columnBest Then
2219             columnBest = Abs(CDbl(matrix(first + 3 * i + 2)))
2220             columnAxis = i
        End If
2222         If Abs(CDbl(matrix(first + 6 + i))) > rowBest Then
2223             rowBest = Abs(CDbl(matrix(first + 6 + i)))
2224             rowAxis = i
        End If
    Next i
2227     If Abs(columnBest - 1#) > 0.000001 Or Abs(rowBest - 1#) > 0.000001 Or columnAxis <> rowAxis Then Err.Raise 5, , "The drawing view is not an axis-aligned view: " & NumberList(matrix)
2228     ViewDrop = columnAxis
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2234     first = LBound(matrix)
2235     For j = 0 To 2
2236         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2238     For i = 0 To 2
2239         For j = 0 To 2
2240             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2243     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2247     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2255     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2260     For i = 0 To 2
2261         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2263     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2269     stored = record(key)
2270     If convert = 0 Then
2271         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2273         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2284     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2286     matrix = view.ModelToViewTransform.ArrayData
2287     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2289     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2290     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2291     Set found = New Collection
2292     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2294         Set curve = entity.GetCurve()
2295         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2297             If curve.IsLine() Then
2298                 Set record = CreateObject("Scripting.Dictionary")
2299                 record("kind") = "line"
2300                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2302                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2304                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2306                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2309                 parameters = curve.CircleParams
2310                 Set record = CreateObject("Scripting.Dictionary")
2311                 record("kind") = "circle"
2312                 Set record("entity") = entity
2313                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2315                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2320     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2321     chosen = -1
2322     For convert = 0 To 1
2323         ok = True
2324         For Each record In found
2325             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2326             If record("kind") = "line" Then
2327                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2330         If ok Then
2331             chosen = convert
2332             Exit For
        End If
    Next convert
2335     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2336     spaceName = IIf(chosen = 0, "model", "view")
2337     For Each record In found
2338         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2339         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2341     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2347     For Each record In records
2348         If record("kind") = "line" Then
2349             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2350                 Set PlanSingle = record
2351                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2360     For Each record In records
2361         If record("kind") = "circle" Then
2362             If NearFlat(record("a"), point) Then
2363                 Set PlanReference = record
2364                 Exit Function
            End If
        End If
    Next record
2368     For Each record In records
2369         If record("kind") = "line" Then
2370             a = record("a")
2371             b = record("b")
2372             runX = b(0) - a(0)
2373             runY = b(1) - a(1)
2374             size = Sqr(runX * runX + runY * runY)
2375             If size > 0.000000001 Then
2376                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2377                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2378                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2379                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2380                         Set PlanReference = record
2381                         Exit Function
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
2393     dx = second(0) - first(0)
2394     dy = second(1) - first(1)
2395     length = Sqr(dx * dx + dy * dy)
2396     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2397     Set lineRecord = PlanSingle(records, first, second)
2398     If Not lineRecord Is Nothing Then
2399         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2401         DimensionPlan.Add lineRecord
2402         Exit Function
    End If
2404     Set one = PlanReference(records, first, dx / length, dy / length)
2405     Set two = PlanReference(records, second, dx / length, dy / length)
2406     If one Is Nothing Or two Is Nothing Then Exit Function
2407     If one Is two Then Exit Function
2408     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2410     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2412     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2416     On Error GoTo Failed
2417     Pick entity, appendSelection, 0
2418     TryPick = True
2419     Exit Function
Failed:
2421     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2428     doc.ClearSelection2 True
2429     If source Is Nothing Then
2430         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2432         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2435         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2437         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2439         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2441     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2443     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2445     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2446         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2448         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2450         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2452         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2453         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2455     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2461     For Each record In plan
2462         If Len(kinds) > 0 Then kinds = kinds & "+"
2463         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2466     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2468     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2470     doc.ClearSelection2 True
2471     Set pickView = view
2472     i = 0
2473     For Each record In plan
2474         If Not TryPick(record("entity"), i > 0) Then
2475             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2477             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2478             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2480         i = i + 1
    Next record
2482     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2484     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
2486     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
2488     Set display = doc.AddDimension2(textX, textY, 0#)
2489     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
2491     Set dimensionValue = display.GetDimension2(0)
2492     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
2494     measured = dimensionValue.SystemValue / 0.001
2495     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2497     doc.ClearSelection2 True
2498     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2504     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
2506     Set view = drawingInterface.GetFirstView()
2507     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
2509         Set display = view.GetFirstDisplayDimension5()
2510         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
2512             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2513             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
2515             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
2517             If seen.Exists(key) Then
2518                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
2521                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
2524             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
2527         Set view = view.GetNextView()
    Loop
2529     For i = LBound(expected) To UBound(expected)
2530         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
2532         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2533         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
2535             seen.Remove key
        Else
2537             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
2541     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2542     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
2553     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
2555     Set sheetObject = drawingInterface.GetCurrentSheet()
2556     Require sheetObject, "The new drawing has no current sheet"
2557     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
2559     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
2560     labels = Array("base", "vertical", "beside")
2561     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
2562     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
2563     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
2564     For k = 0 To 2
2565         Set activeView = views(k)
2566         axes(k) = ViewDrop(activeView)
2567         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
2569         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
2571     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
2572     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
2573     ReDim expected(UBound(dims))
2574     For index = 0 To UBound(dims)
2575         dimensionItem = dims(index)
2576         expected(index) = CDbl(dimensionItem(0))
2577         chosenView = -1
2578         For k = 0 To 2
2579             If Not cacheDone(k) Then
2580                 Set activeView = views(k)
2581                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
2582                 cacheDone(k) = True
            End If
2584             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
2585             If Not plan Is Nothing Then
2586                 chosenView = k
2587                 Exit For
            End If
        Next k
2590         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
2591         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
2593         outline = activeView.GetOutline()
2594         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
2595         text = ""
    stepLabel = currentIdentity & ": Count"
2597         For k = 0 To plan.Count - 1
2598             If k > 0 Then text = text & " + "
2599             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
2602         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
2604     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2611     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2613     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2614     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2616     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2617     If Err.Number = 0 Then SaveFile path
2618     failureNumber = Err.Number
2619     failure = Err.Description
2620     failingStep = stepLabel
2621     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2623     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2624     stepLabel = failingStep
2625     On Error GoTo 0
2626     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2627     stepLabel = currentIdentity & ": DXF file check"
2628     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
2630     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
2632     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
2634     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
2639     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
2640     Set BreakCornerFeature = NewestFeature()
2641     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2643     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
2649     Set FoldedFlatPattern = FindFeature("FlatPattern")
2650     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
2652     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
2653     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
2654     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
2666     along = distance: across = distance * Tan(angle)
2667     If wantFlipped Then
2668         wanted = across: other = along
    Else
2670         wanted = along: other = across
    End If
2672     flipBit = wantFlipped
2673     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2675         doc.ClearSelection2 True
2676         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
2677         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2679         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
2680         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
2681         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
2683         closeFlag = face.GetClosestPointOn(ex, ey, ez)
2684         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
2685         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
2686         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
2687         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2689         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2691         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2693         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
2694         flipBit = Not flipBit
    Next attempt
2696     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
2697     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
2704     RecordMitigation "fillet3-variable-doc-example", True, True
2705     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2707     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
2709         doc.ClearSelection2 True
2710         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
2713     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
2714     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean
2725     RecordMitigation "fillet-variable-featuredata", True, True
2726     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
2727     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
2728     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
2730     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2732     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
2733     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
2735     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
2736     Set edgeArray(0) = edge
2737     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
2739     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
2741     count = filletData.FilletItemsCount
2742     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
2744         RecordMitigation "fillet-variable-access-selections", True, True
2745         firstCount = count
2746         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
    stepLabel = currentIdentity & ": AccessSelections"
2748         accessed = filletData.AccessSelections(doc, Nothing)
2749         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
2751         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
2753         count = filletData.FilletItemsCount
2754         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2756             If accessed Then filletData.ReleaseSelectionAccess
2757             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
2759         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
2762     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
2764     Set ends(1) = edge.GetEndVertex()
2765     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
2767         Set filletItem = filletData.GetFilletItemAtIndex(index)
2768         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
2769         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
2771         point = filletItem.GetPoint()
2772         failure = Err.Description
2773         If Err.Number <> 0 Then point = Empty
2774         Err.Clear
2775         On Error GoTo 0
2776         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
2777         matched = -1
2778         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
2780             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
2782         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
2783         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
2784         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
2786         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2789     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2791     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
2792     If VariableFilletFeatureData Is Nothing Then
2793         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
2795         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function DesignId(ByVal index As Long) As String
2800     Select Case index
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
        Case 97: DesignId = "D04a"
        Case 98: DesignId = "D05a"
    End Select
End Function

Private Function Unsupported(ByVal index As Long) As String
2904     Select Case index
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
    End Select
End Function

Private Function VersionGate(ByVal index As Long, ByVal major As Long) As String
3008     Select Case index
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
3020     Select Case index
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
    End Select
End Sub

Private Sub VerifyDesign(ByVal index As Long)
3124     checkFailures = ""
3125     checkReport = ""
3126     Select Case index
        Case 0
3128             ExpectVolume 6000.0#
3129             ExpectBound 0, -1, -10.0#
3130             ExpectBound 1, -1, -15.0#
3131             ExpectBound 2, -1, 0.0#
3132             ExpectBound 0, 1, 10.0#
3133             ExpectBound 1, 1, 15.0#
3134             ExpectBound 2, 1, 10.0#
        Case 1
3136             ExpectVolume 7200.0#
3137             ExpectBound 0, -1, -10.0#
3138             ExpectBound 1, -1, -15.0#
3139             ExpectBound 2, -1, 0.0#
3140             ExpectBound 0, 1, 10.0#
3141             ExpectBound 1, 1, 15.0#
3142             ExpectBound 2, 1, 12.0#
        Case 2
3144             ExpectVolume 62831.85#
3145             ExpectBound 0, -1, -30.0#
3146             ExpectBound 1, -1, -30.0#
3147             ExpectBound 2, -1, 0.0#
3148             ExpectBound 0, 1, 30.0#
3149             ExpectBound 1, 1, 30.0#
3150             ExpectBound 2, 1, 40.0#
        Case 3
3152             ExpectVolume 47123.89#
3153             ExpectBound 2, -1, 0.0#
3154             ExpectBound 2, 1, 40.0#
        Case 4
3156             ExpectVolume 5803.65#
3157             ExpectBound 0, -1, -10.0#
3158             ExpectBound 1, -1, -15.0#
3159             ExpectBound 2, -1, 0.0#
3160             ExpectBound 0, 1, 10.0#
3161             ExpectBound 1, 1, 15.0#
3162             ExpectBound 2, 1, 10.0#
        Case 5
3164             ExpectVolume 5671.7#
3165             ExpectBound 0, -1, -10.0#
3166             ExpectBound 1, -1, -15.0#
3167             ExpectBound 2, -1, 0.0#
3168             ExpectBound 0, 1, 10.0#
3169             ExpectBound 1, 1, 15.0#
3170             ExpectBound 2, 1, 10.0#
        Case 6
3172             ExpectVolume 5991.42#
3173             ExpectBound 0, -1, -10.0#
3174             ExpectBound 1, -1, -15.0#
3175             ExpectBound 2, -1, 0.0#
3176             ExpectBound 0, 1, 10.0#
3177             ExpectBound 1, 1, 15.0#
3178             ExpectBound 2, 1, 10.0#
        Case 7
3180             ExpectVolume 5980.69#
3181             ExpectBound 0, -1, -10.0#
3182             ExpectBound 1, -1, -15.0#
3183             ExpectBound 2, -1, 0.0#
3184             ExpectBound 0, 1, 10.0#
3185             ExpectBound 1, 1, 15.0#
3186             ExpectBound 2, 1, 10.0#
        Case 8
3188             ExpectVolume 5982.83#
3189             ExpectBound 0, -1, -10.0#
3190             ExpectBound 1, -1, -15.0#
3191             ExpectBound 2, -1, 0.0#
3192             ExpectBound 0, 1, 10.0#
3193             ExpectBound 1, 1, 15.0#
3194             ExpectBound 2, 1, 10.0#
        Case 9
3196             ExpectBound 0, -1, -10.0#
3197             ExpectBound 1, -1, -15.0#
3198             ExpectBound 2, -1, 0.0#
3199             ExpectBound 0, 1, 10.0#
3200             ExpectBound 1, 1, 15.0#
3201             ExpectBound 2, 1, 10.0#
        Case 10
3203             ExpectBound 0, -1, -10.0#
3204             ExpectBound 1, -1, -15.0#
3205             ExpectBound 2, -1, 0.0#
3206             ExpectBound 0, 1, 10.0#
3207             ExpectBound 1, 1, 15.0#
3208             ExpectBound 2, 1, 10.0#
        Case 11
3210             ExpectVolume 5990.0#
3211             ExpectBound 0, -1, -10.0#
3212             ExpectBound 1, -1, -15.0#
3213             ExpectBound 2, -1, 0.0#
3214             ExpectBound 0, 1, 10.0#
3215             ExpectBound 1, 1, 15.0#
3216             ExpectBound 2, 1, 10.0#
        Case 12
3218             ExpectVolume 5977.5#
3219             ExpectBound 0, -1, -10.0#
3220             ExpectBound 1, -1, -15.0#
3221             ExpectBound 2, -1, 0.0#
3222             ExpectBound 0, 1, 10.0#
3223             ExpectBound 1, 1, 15.0#
3224             ExpectBound 2, 1, 10.0#
        Case 13
3226             ExpectVolume 5980.0#
3227             ExpectBound 0, -1, -10.0#
3228             ExpectBound 1, -1, -15.0#
3229             ExpectBound 2, -1, 0.0#
3230             ExpectBound 0, 1, 10.0#
3231             ExpectBound 1, 1, 15.0#
3232             ExpectBound 2, 1, 10.0#
        Case 14
3234             ExpectVolume 5980.0#
3235             ExpectBound 0, -1, -10.0#
3236             ExpectBound 1, -1, -15.0#
3237             ExpectBound 2, -1, 0.0#
3238             ExpectBound 0, 1, 10.0#
3239             ExpectBound 1, 1, 15.0#
3240             ExpectBound 2, 1, 10.0#
        Case 15
3242             ExpectVolume 5976.91#
3243             ExpectBound 0, -1, -10.0#
3244             ExpectBound 1, -1, -15.0#
3245             ExpectBound 2, -1, 0.0#
3246             ExpectBound 0, 1, 10.0#
3247             ExpectBound 1, 1, 15.0#
3248             ExpectBound 2, 1, 10.0#
        Case 16
3250             ExpectVolume 5976.91#
3251             ExpectBound 0, -1, -10.0#
3252             ExpectBound 1, -1, -15.0#
3253             ExpectBound 2, -1, 0.0#
3254             ExpectBound 0, 1, 10.0#
3255             ExpectBound 1, 1, 15.0#
3256             ExpectBound 2, 1, 10.0#
        Case 17
3258             ExpectVolume 2098.5#
3259             ExpectBound 0, -1, -10.0#
3260             ExpectBound 1, -1, -15.0#
3261             ExpectBound 2, -1, 0.0#
3262             ExpectBound 0, 1, 10.0#
3263             ExpectBound 1, 1, 15.0#
3264             ExpectBound 2, 1, 10.0#
        Case 18
3266             ExpectVolume 2672.0#
3267             ExpectBound 0, -1, -10.0#
3268             ExpectBound 1, -1, -15.0#
3269             ExpectBound 2, -1, 0.0#
3270             ExpectBound 0, 1, 10.0#
3271             ExpectBound 1, 1, 15.0#
3272             ExpectBound 2, 1, 10.0#
        Case 19
3274             ExpectVolume 11623.01#
3275             ExpectBound 0, -1, 0.0#
3276             ExpectBound 1, -1, 0.0#
3277             ExpectBound 2, -1, 0.0#
3278             ExpectBound 0, 1, 60.0#
3279             ExpectBound 1, 1, 40.0#
3280             ExpectBound 2, 1, 5.0#
        Case 20
3282             ExpectVolume 11497.35#
3283             ExpectBound 0, -1, 0.0#
3284             ExpectBound 1, -1, 0.0#
3285             ExpectBound 2, -1, 0.0#
3286             ExpectBound 0, 1, 60.0#
3287             ExpectBound 1, 1, 40.0#
3288             ExpectBound 2, 1, 5.0#
        Case 21
3290             ExpectVolume 13288.94#
3291             ExpectBound 0, -1, -30.0#
3292             ExpectBound 1, -1, -30.0#
3293             ExpectBound 2, -1, 0.0#
3294             ExpectBound 0, 1, 30.0#
3295             ExpectBound 1, 1, 30.0#
3296             ExpectBound 2, 1, 5.0#
        Case 22
3298             ExpectVolume 13006.19#
3299             ExpectBound 0, -1, -30.0#
3300             ExpectBound 1, -1, -30.0#
3301             ExpectBound 2, -1, 0.0#
3302             ExpectBound 0, 1, 30.0#
3303             ExpectBound 1, 1, 30.0#
3304             ExpectBound 2, 1, 5.0#
        Case 23
3306             ExpectVolume 6250.0#
3307             ExpectBound 0, -1, -10.0#
3308             ExpectBound 1, -1, -20.0#
3309             ExpectBound 2, -1, 0.0#
3310             ExpectBound 0, 1, 10.0#
3311             ExpectBound 1, 1, 20.0#
3312             ExpectBound 2, 1, 10.0#
        Case 24
3314             ExpectVolume 6300.0#
3315             ExpectBound 0, -1, -10.0#
3316             ExpectBound 1, -1, -20.0#
3317             ExpectBound 2, -1, 0.0#
3318             ExpectBound 0, 1, 10.0#
3319             ExpectBound 1, 1, 20.0#
3320             ExpectBound 2, 1, 10.0#
        Case 25
3322             ExpectVolume 825.71#
        Case 26
3324             ExpectVolume 1290.17#
        Case 27
3326             ExpectBound 0, -1, -10.0#
3327             ExpectBound 1, -1, -10.0#
3328             ExpectBound 2, -1, 0.0#
3329             ExpectBound 0, 1, 10.0#
3330             ExpectBound 1, 1, 10.0#
3331             ExpectBound 2, 1, 30.0#
        Case 28
3333             ExpectBound 0, -1, -10.0#
3334             ExpectBound 1, -1, -10.0#
3335             ExpectBound 2, -1, 0.0#
3336             ExpectBound 0, 1, 10.0#
3337             ExpectBound 1, 1, 10.0#
3338             ExpectBound 2, 1, 40.0#
        Case 29
3340             ExpectVolume 6000.0#
3341             ExpectSize 0, 20.0#
3342             ExpectSize 1, 30.0#
3343             ExpectSize 2, 10.0#
        Case 30
3345             ExpectVolume 9375.0#
3346             ExpectSize 0, 25.0#
3347             ExpectSize 1, 30.0#
3348             ExpectSize 2, 12.5#
        Case 31
3350             ExpectVolume 392.7#
3351             ExpectBound 0, -1, -5.0#
3352             ExpectBound 1, -1, -5.0#
3353             ExpectBound 2, -1, 15.0#
3354             ExpectBound 0, 1, 5.0#
3355             ExpectBound 1, 1, 5.0#
3356             ExpectBound 2, 1, 20.0#
        Case 32
3358             ExpectVolume 392.7#
3359             ExpectBound 0, -1, -5.0#
3360             ExpectBound 1, -1, -5.0#
3361             ExpectBound 2, -1, 20.0#
3362             ExpectBound 0, 1, 5.0#
3363             ExpectBound 1, 1, 5.0#
3364             ExpectBound 2, 1, 25.0#
        Case 33
3366             ExpectVolume 299.43#
        Case 34
3368             ExpectVolume 318.09#
        Case 35
3370             ExpectVolume 6000.0#
3371             ExpectBound 0, -1, -10.0#
3372             ExpectBound 1, -1, -15.0#
3373             ExpectBound 2, -1, 0.0#
3374             ExpectBound 0, 1, 10.0#
3375             ExpectBound 1, 1, 15.0#
3376             ExpectBound 2, 1, 10.0#
        Case 36
3378             ExpectVolume 6000.0#
3379             ExpectBound 0, -1, -10.0#
3380             ExpectBound 1, -1, -15.0#
3381             ExpectBound 2, -1, 0.0#
3382             ExpectBound 0, 1, 10.0#
3383             ExpectBound 1, 1, 15.0#
3384             ExpectBound 2, 1, 10.0#
        Case 37
3386             ExpectVolume 392.7#
3387             ExpectSize 0, 5.0#
3388             ExpectSize 1, 5.0#
3389             ExpectSize 2, 20.0#
        Case 38
3391             ExpectVolume 12000.0#
3392             ExpectBound 0, -1, 0.0#
3393             ExpectBound 1, -1, 0.0#
3394             ExpectBound 2, -1, 0.0#
3395             ExpectBound 0, 1, 100.0#
3396             ExpectBound 1, 1, 60.0#
3397             ExpectBound 2, 1, 2.0#
3398             ExpectSheet "bend_radius", 1.0#
3399             ExpectSheet "k_factor", 0.44#
3400             ExpectSheet "thickness", 2.0#
        Case 39
3402             ExpectVolume 15000.0#
3403             ExpectBound 0, -1, 0.0#
3404             ExpectBound 1, -1, 0.0#
3405             ExpectBound 2, -1, 0.0#
3406             ExpectBound 0, 1, 100.0#
3407             ExpectBound 1, 1, 60.0#
3408             ExpectBound 2, 1, 2.5#
3409             ExpectSheet "bend_radius", 1.0#
3410             ExpectSheet "k_factor", 0.44#
3411             ExpectSheet "thickness", 2.5#
        Case 40
3413             ExpectVolume 15428.32#
3414             ExpectBound 0, -1, 0.0#
3415             ExpectBound 1, -1, 0.0#
3416             ExpectBound 2, -1, 0.0#
3417             ExpectBound 0, 1, 100.0#
3418             ExpectBound 2, 1, 20.0#
3419             ExpectSheet "bend_radius", 1.0#
3420             ExpectSheet "k_factor", 0.44#
3421             ExpectSheet "thickness", 2.0#
        Case 41
3423             ExpectVolume 16428.32#
3424             ExpectBound 0, -1, 0.0#
3425             ExpectBound 1, -1, 0.0#
3426             ExpectBound 2, -1, 0.0#
3427             ExpectBound 0, 1, 100.0#
3428             ExpectBound 2, 1, 25.0#
3429             ExpectSheet "bend_radius", 1.0#
3430             ExpectSheet "k_factor", 0.44#
3431             ExpectSheet "thickness", 2.0#
        Case 42
3433             ExpectSheet "bend_radius", 1.0#
3434             ExpectSheet "k_factor", 0.44#
3435             ExpectSheet "thickness", 2.0#
        Case 43
3437             ExpectSheet "bend_radius", 1.0#
3438             ExpectSheet "k_factor", 0.44#
3439             ExpectSheet "thickness", 2.0#
        Case 44
3441             ExpectSheet "bend_radius", 1.0#
3442             ExpectSheet "k_factor", 0.44#
3443             ExpectSheet "thickness", 2.0#
        Case 45
3445             ExpectBound 0, -1, 0.0#
3446             ExpectBound 1, -1, 0.0#
3447             ExpectBound 2, -1, 0.0#
3448             ExpectBound 0, 1, 100.0#
3449             ExpectBound 2, 1, 20.0#
3450             ExpectSheet "bend_radius", 1.0#
3451             ExpectSheet "k_factor", 0.44#
3452             ExpectSheet "thickness", 2.0#
        Case 46
3454             ExpectBound 0, -1, 0.0#
3455             ExpectBound 1, -1, 0.0#
3456             ExpectBound 2, -1, 0.0#
3457             ExpectBound 0, 1, 100.0#
3458             ExpectBound 2, 1, 20.0#
3459             ExpectSheet "bend_radius", 1.0#
3460             ExpectSheet "k_factor", 0.44#
3461             ExpectSheet "thickness", 2.0#
        Case 47
3463             ExpectVolume 15428.32#
3464             ExpectBound 0, -1, 0.0#
3465             ExpectBound 1, -1, 0.0#
3466             ExpectBound 2, -1, 0.0#
3467             ExpectBound 0, 1, 100.0#
3468             ExpectBound 2, 1, 20.0#
3469             ExpectSheet "bend_radius", 1.0#
3470             ExpectSheet "k_factor", 0.44#
3471             ExpectSheet "thickness", 2.0#
        Case 49
3473             ExpectBound 0, -1, 0.0#
3474             ExpectBound 1, -1, 0.0#
3475             ExpectBound 2, -1, 0.0#
3476             ExpectBound 2, 1, 20.0#
3477             ExpectSheet "bend_radius", 1.0#
3478             ExpectSheet "k_factor", 0.44#
3479             ExpectSheet "thickness", 2.0#
        Case 50
3481             ExpectBound 0, -1, 0.0#
3482             ExpectBound 1, -1, 0.0#
3483             ExpectBound 2, -1, 0.0#
3484             ExpectBound 2, 1, 20.0#
3485             ExpectSheet "bend_radius", 1.0#
3486             ExpectSheet "k_factor", 0.44#
3487             ExpectSheet "thickness", 2.0#
        Case 51
3489             ExpectBound 0, -1, 0.0#
3490             ExpectBound 1, -1, 0.0#
3491             ExpectBound 2, -1, 0.0#
3492             ExpectBound 2, 1, 20.0#
3493             ExpectSheet "bend_radius", 1.0#
3494             ExpectSheet "k_factor", 0.44#
3495             ExpectSheet "thickness", 2.0#
        Case 52
3497             ExpectBound 0, -1, 0.0#
3498             ExpectBound 1, -1, 0.0#
3499             ExpectBound 2, -1, 0.0#
3500             ExpectBound 2, 1, 20.0#
3501             ExpectSheet "bend_radius", 1.0#
3502             ExpectSheet "k_factor", 0.44#
3503             ExpectSheet "thickness", 2.0#
        Case 53
3505             ExpectBound 0, -1, 0.0#
3506             ExpectBound 1, -1, 0.0#
3507             ExpectBound 2, -1, 0.0#
3508             ExpectBound 2, 1, 20.0#
3509             ExpectSheet "bend_radius", 1.0#
3510             ExpectSheet "k_factor", 0.44#
3511             ExpectSheet "thickness", 2.0#
        Case 54
3513             ExpectBound 0, -1, 0.0#
3514             ExpectBound 1, -1, 0.0#
3515             ExpectBound 2, -1, 0.0#
3516             ExpectBound 2, 1, 20.0#
3517             ExpectSheet "bend_radius", 1.0#
3518             ExpectSheet "k_factor", 0.44#
3519             ExpectSheet "thickness", 2.0#
        Case 55
3521             ExpectVolume 16970.8#
3522             ExpectSheet "bend_radius", 1.0#
3523             ExpectSheet "k_factor", 0.44#
3524             ExpectSheet "thickness", 2.0#
        Case 56
3526             ExpectVolume 17027.88#
3527             ExpectSheet "bend_radius", 1.0#
3528             ExpectSheet "k_factor", 0.44#
3529             ExpectSheet "thickness", 2.0#
        Case 60
3531             ExpectVolume 16970.8#
3532             ExpectSheet "bend_radius", 1.0#
3533             ExpectSheet "k_factor", 0.44#
3534             ExpectSheet "thickness", 2.0#
        Case 61
3536             ExpectSheet "bend_radius", 1.0#
3537             ExpectSheet "k_factor", 0.44#
3538             ExpectSheet "thickness", 2.0#
        Case 62
3540             ExpectBound 0, -1, 0.0#
3541             ExpectBound 1, -1, 0.0#
3542             ExpectBound 2, -1, 0.0#
3543             ExpectBound 2, 1, 20.0#
3544             ExpectSheet "bend_radius", 1.0#
3545             ExpectSheet "k_factor", 0.44#
3546             ExpectSheet "thickness", 2.0#
        Case 63
3548             ExpectVolume 15428.32#
3549             ExpectSheet "bend_radius", 1.0#
3550             ExpectSheet "k_factor", 0.44#
3551             ExpectSheet "thickness", 2.0#
        Case 64
3553             ExpectVolume 15428.32#
3554             ExpectSheet "bend_radius", 1.0#
3555             ExpectSheet "k_factor", 0.44#
3556             ExpectSheet "thickness", 2.0#
        Case 65
3558             ExpectVolume 15428.32#
3559             ExpectSheet "bend_radius", 1.0#
3560             ExpectSheet "k_factor", 0.44#
3561             ExpectSheet "thickness", 2.0#
        Case 66
3563             ExpectVolume 15428.32#
3564             ExpectSheet "bend_radius", 1.0#
3565             ExpectSheet "k_factor", 0.44#
3566             ExpectSheet "thickness", 2.0#
        Case 67
3568             ExpectVolume 11996.14#
3569             ExpectBound 0, -1, 0.0#
3570             ExpectBound 1, -1, 0.0#
3571             ExpectBound 2, -1, 0.0#
3572             ExpectBound 0, 1, 100.0#
3573             ExpectBound 1, 1, 60.0#
3574             ExpectBound 2, 1, 2.0#
3575             ExpectSheet "bend_radius", 1.0#
3576             ExpectSheet "k_factor", 0.44#
3577             ExpectSheet "thickness", 2.0#
        Case 68
3579             ExpectVolume 11989.27#
3580             ExpectBound 0, -1, 0.0#
3581             ExpectBound 1, -1, 0.0#
3582             ExpectBound 2, -1, 0.0#
3583             ExpectBound 0, 1, 100.0#
3584             ExpectBound 1, 1, 60.0#
3585             ExpectBound 2, 1, 2.0#
3586             ExpectSheet "bend_radius", 1.0#
3587             ExpectSheet "k_factor", 0.44#
3588             ExpectSheet "thickness", 2.0#
        Case 69
3590             ExpectVolume 11984.55#
3591             ExpectBound 0, -1, 0.0#
3592             ExpectBound 1, -1, 0.0#
3593             ExpectBound 2, -1, 0.0#
3594             ExpectBound 0, 1, 100.0#
3595             ExpectBound 1, 1, 60.0#
3596             ExpectBound 2, 1, 2.0#
3597             ExpectSheet "bend_radius", 1.0#
3598             ExpectSheet "k_factor", 0.44#
3599             ExpectSheet "thickness", 2.0#
        Case 70
3601             ExpectVolume 11943.45#
3602             ExpectBound 0, -1, 0.0#
3603             ExpectBound 1, -1, 0.0#
3604             ExpectBound 2, -1, 0.0#
3605             ExpectBound 0, 1, 100.0#
3606             ExpectBound 1, 1, 60.0#
3607             ExpectBound 2, 1, 2.0#
3608             ExpectSheet "bend_radius", 1.0#
3609             ExpectSheet "k_factor", 0.44#
3610             ExpectSheet "thickness", 2.0#
        Case 71
3612             ExpectVolume 11830.35#
3613             ExpectBound 0, -1, 0.0#
3614             ExpectBound 1, -1, 0.0#
3615             ExpectBound 2, -1, 0.0#
3616             ExpectBound 0, 1, 100.0#
3617             ExpectBound 1, 1, 60.0#
3618             ExpectBound 2, 1, 2.0#
3619             ExpectSheet "bend_radius", 1.0#
3620             ExpectSheet "k_factor", 0.44#
3621             ExpectSheet "thickness", 2.0#
        Case 72
3623             ExpectVolume 11660.71#
3624             ExpectBound 0, -1, 0.0#
3625             ExpectBound 1, -1, 0.0#
3626             ExpectBound 2, -1, 0.0#
3627             ExpectBound 0, 1, 100.0#
3628             ExpectBound 1, 1, 60.0#
3629             ExpectBound 2, 1, 2.0#
3630             ExpectSheet "bend_radius", 1.0#
3631             ExpectSheet "k_factor", 0.44#
3632             ExpectSheet "thickness", 2.0#
        Case 73
3634             ExpectVolume 11660.71#
3635             ExpectBound 0, -1, 0.0#
3636             ExpectBound 1, -1, 0.0#
3637             ExpectBound 2, -1, 0.0#
3638             ExpectBound 0, 1, 100.0#
3639             ExpectBound 1, 1, 60.0#
3640             ExpectBound 2, 1, 2.0#
3641             ExpectSheet "bend_radius", 1.0#
3642             ExpectSheet "k_factor", 0.44#
3643             ExpectSheet "thickness", 2.0#
        Case 97
3645             ExpectVolume 9608.63#
3646             ExpectBound 0, -1, 0.0#
3647             ExpectBound 1, -1, 0.0#
3648             ExpectBound 2, -1, 0.0#
3649             ExpectBound 0, 1, 40.0#
3650             ExpectBound 1, 1, 30.0#
3651             ExpectBound 2, 1, 30.0#
    End Select
3653     FinishChecks
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
3657     Select Case index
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
    End Select
End Function

Private Function IsDrawing(ByVal index As Long) As Boolean
3761     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
3765     Select Case index
        Case 98: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
3771     Select Case index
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
3847             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3848             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
3850             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3851             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
3853             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3854             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
3856             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3857             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
3859             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3860             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
3862             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3863             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
3865             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3866             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
3868             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3869             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
3871             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3872             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
3874             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3875             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
3877             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3878             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
3880             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
3881             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
3883             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
3884             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
3886             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3887             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
3889             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3890             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
3892             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3893             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
3895             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3896             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
3898             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3899             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
3901             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3902             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
3904             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3905             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
3907             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3908             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
3910             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3911             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
3913             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3914             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
        Case 98
3917             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3926     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3929     doc.ClearSelection2 True
3930     StartSketch "XY", Nothing, 0.0#
3931     p = LocalPoint(0.0#, 0.0#, 0.0#)
3932     q = p
3933     p(0) = p(0) - 0.01#
3934     p(1) = p(1) - 0.015#
3935     q(0) = q(0) + 0.01#
3936     q(1) = q(1) + 0.015#
3937     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3938     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3940     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3941     EndEntity
3942     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3943     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3944     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3946     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3948     doc.SketchManager.InsertSketch True
3949     Set feature = NewestFeature()
3950     Remember "0", feature
3951     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3954     doc.ClearSelection2 True
3955     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3957     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3959     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3960     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3968     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3971     doc.ClearSelection2 True
3972     StartSketch "XY", Nothing, 0.0#
3973     p = LocalPoint(0.0#, 0.0#, 0.0#)
3974     q = p
3975     p(0) = p(0) - 0.01#
3976     p(1) = p(1) - 0.015#
3977     q(0) = q(0) + 0.01#
3978     q(1) = q(1) + 0.015#
3979     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3980     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3982     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3983     EndEntity
3984     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3985     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3986     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3988     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3990     doc.SketchManager.InsertSketch True
3991     Set feature = NewestFeature()
3992     Remember "0", feature
3993     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3996     doc.ClearSelection2 True
3997     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3999     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4001     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4002     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4011     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4014     doc.ClearSelection2 True
4015     StartSketch "XZ", Nothing, 0.0#
4016     p = LocalPoint(0.02#, 0.0#, 0.0#)
4017     q = LocalPoint(0.03#, 0.0#, 0.04#)
4018     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4019     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4021     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4022     EndEntity
4023     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4024     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4025     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4027     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4029     doc.SketchManager.InsertSketch True
4030     Set feature = NewestFeature()
4031     Remember "0", feature
4032     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4035     doc.ClearSelection2 True
4036     Set feature = Ref("last")
4037     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4039     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4041     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4043     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4045     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4046     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4055     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4058     doc.ClearSelection2 True
4059     StartSketch "XZ", Nothing, 0.0#
4060     p = LocalPoint(0.02#, 0.0#, 0.0#)
4061     q = LocalPoint(0.03#, 0.0#, 0.04#)
4062     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4063     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4065     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4066     EndEntity
4067     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4068     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4069     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4071     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4073     doc.SketchManager.InsertSketch True
4074     Set feature = NewestFeature()
4075     Remember "0", feature
4076     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4079     doc.ClearSelection2 True
4080     Set feature = Ref("last")
4081     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4083     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4085     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4087     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4089     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4090     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4099     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4102     doc.ClearSelection2 True
4103     StartSketch "XY", Nothing, 0.0#
4104     p = LocalPoint(0.0#, 0.0#, 0.0#)
4105     q = p
4106     p(0) = p(0) - 0.01#
4107     p(1) = p(1) - 0.015#
4108     q(0) = q(0) + 0.01#
4109     q(1) = q(1) + 0.015#
4110     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4111     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4113     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4114     EndEntity
4115     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4116     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4117     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4119     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4121     doc.SketchManager.InsertSketch True
4122     Set feature = NewestFeature()
4123     Remember "0", feature
4124     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4125     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4127     doc.ClearSelection2 True
4128     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4130     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4132     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4133     Remember "1", feature
4134     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4137     doc.ClearSelection2 True
4138     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4139     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4141     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4142     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4151     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4152     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4154     doc.ClearSelection2 True
4155     StartSketch "XY", Nothing, 0.0#
4156     p = LocalPoint(0.0#, 0.0#, 0.0#)
4157     q = p
4158     p(0) = p(0) - 0.01#
4159     p(1) = p(1) - 0.015#
4160     q(0) = q(0) + 0.01#
4161     q(1) = q(1) + 0.015#
4162     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4163     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4165     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4166     EndEntity
4167     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4168     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4169     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4171     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4173     doc.SketchManager.InsertSketch True
4174     Set feature = NewestFeature()
4175     Remember "0", feature
4176     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4179     doc.ClearSelection2 True
4180     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4182     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4184     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4185     Remember "1", feature
4186     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4189     doc.ClearSelection2 True
4190     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4191     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4193     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
4194     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4202     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4205     doc.ClearSelection2 True
4206     StartSketch "XY", Nothing, 0.0#
4207     p = LocalPoint(0.0#, 0.0#, 0.0#)
4208     q = p
4209     p(0) = p(0) - 0.01#
4210     p(1) = p(1) - 0.015#
4211     q(0) = q(0) + 0.01#
4212     q(1) = q(1) + 0.015#
4213     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4214     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4216     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4217     EndEntity
4218     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4219     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4220     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4222     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4224     doc.SketchManager.InsertSketch True
4225     Set feature = NewestFeature()
4226     Remember "0", feature
4227     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4230     doc.ClearSelection2 True
4231     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4233     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4235     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4236     Remember "1", feature
4237     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4240     doc.ClearSelection2 True
4241     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4243     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4244     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4245     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4253     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4256     doc.ClearSelection2 True
4257     StartSketch "XY", Nothing, 0.0#
4258     p = LocalPoint(0.0#, 0.0#, 0.0#)
4259     q = p
4260     p(0) = p(0) - 0.01#
4261     p(1) = p(1) - 0.015#
4262     q(0) = q(0) + 0.01#
4263     q(1) = q(1) + 0.015#
4264     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4265     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4267     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4268     EndEntity
4269     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4270     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4271     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4273     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4275     doc.SketchManager.InsertSketch True
4276     Set feature = NewestFeature()
4277     Remember "0", feature
4278     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4281     doc.ClearSelection2 True
4282     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4284     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4286     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4287     Remember "1", feature
4288     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
4289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4291     doc.ClearSelection2 True
4292     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4294     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4295     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4296     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4304     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4307     doc.ClearSelection2 True
4308     StartSketch "XY", Nothing, 0.0#
4309     p = LocalPoint(0.0#, 0.0#, 0.0#)
4310     q = p
4311     p(0) = p(0) - 0.01#
4312     p(1) = p(1) - 0.015#
4313     q(0) = q(0) + 0.01#
4314     q(1) = q(1) + 0.015#
4315     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4316     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4318     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4319     EndEntity
4320     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4321     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4322     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4324     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4326     doc.SketchManager.InsertSketch True
4327     Set feature = NewestFeature()
4328     Remember "0", feature
4329     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4332     doc.ClearSelection2 True
4333     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4335     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4337     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4338     Remember "1", feature
4339     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4340     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4342     doc.ClearSelection2 True
4343     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
4344     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4346     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4347     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4348     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
4358     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4361     doc.ClearSelection2 True
4362     StartSketch "XY", Nothing, 0.0#
4363     p = LocalPoint(0.0#, 0.0#, 0.0#)
4364     q = p
4365     p(0) = p(0) - 0.01#
4366     p(1) = p(1) - 0.015#
4367     q(0) = q(0) + 0.01#
4368     q(1) = q(1) + 0.015#
4369     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4370     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4372     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4373     EndEntity
4374     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4375     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4376     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4378     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4380     doc.SketchManager.InsertSketch True
4381     Set feature = NewestFeature()
4382     Remember "0", feature
4383     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4386     doc.ClearSelection2 True
4387     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4389     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4391     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4392     Remember "1", feature
4393     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
4394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4396     doc.ClearSelection2 True
4397     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
4398     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
4399     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4401     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
4402     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
4403     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
4404     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
4405     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
4415     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4418     doc.ClearSelection2 True
4419     StartSketch "XY", Nothing, 0.0#
4420     p = LocalPoint(0.0#, 0.0#, 0.0#)
4421     q = p
4422     p(0) = p(0) - 0.01#
4423     p(1) = p(1) - 0.015#
4424     q(0) = q(0) + 0.01#
4425     q(1) = q(1) + 0.015#
4426     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4427     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4429     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4430     EndEntity
4431     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4432     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4433     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4435     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4437     doc.SketchManager.InsertSketch True
4438     Set feature = NewestFeature()
4439     Remember "0", feature
4440     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4443     doc.ClearSelection2 True
4444     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4446     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4448     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4449     Remember "1", feature
4450     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
4451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4453     doc.ClearSelection2 True
4454     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
4455     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
4456     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4458     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
4459     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
4460     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
4461     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
4462     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4470     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4473     doc.ClearSelection2 True
4474     StartSketch "XY", Nothing, 0.0#
4475     p = LocalPoint(0.0#, 0.0#, 0.0#)
4476     q = p
4477     p(0) = p(0) - 0.01#
4478     p(1) = p(1) - 0.015#
4479     q(0) = q(0) + 0.01#
4480     q(1) = q(1) + 0.015#
4481     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4482     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4484     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4485     EndEntity
4486     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4487     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4488     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4490     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4492     doc.SketchManager.InsertSketch True
4493     Set feature = NewestFeature()
4494     Remember "0", feature
4495     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4496     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4498     doc.ClearSelection2 True
4499     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4501     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4503     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4504     Remember "1", feature
4505     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
4506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4508     doc.ClearSelection2 True
4509     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4511     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
4512     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4513     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4521     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4522     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4524     doc.ClearSelection2 True
4525     StartSketch "XY", Nothing, 0.0#
4526     p = LocalPoint(0.0#, 0.0#, 0.0#)
4527     q = p
4528     p(0) = p(0) - 0.01#
4529     p(1) = p(1) - 0.015#
4530     q(0) = q(0) + 0.01#
4531     q(1) = q(1) + 0.015#
4532     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4533     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4535     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4536     EndEntity
4537     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4538     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4539     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4541     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4543     doc.SketchManager.InsertSketch True
4544     Set feature = NewestFeature()
4545     Remember "0", feature
4546     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4547     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4549     doc.ClearSelection2 True
4550     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4552     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4554     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4555     Remember "1", feature
4556     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
4557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4559     doc.ClearSelection2 True
4560     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4562     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
4563     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4564     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4572     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4575     doc.ClearSelection2 True
4576     StartSketch "XY", Nothing, 0.0#
4577     p = LocalPoint(0.0#, 0.0#, 0.0#)
4578     q = p
4579     p(0) = p(0) - 0.01#
4580     p(1) = p(1) - 0.015#
4581     q(0) = q(0) + 0.01#
4582     q(1) = q(1) + 0.015#
4583     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4584     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4586     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4587     EndEntity
4588     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4589     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4590     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4592     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4594     doc.SketchManager.InsertSketch True
4595     Set feature = NewestFeature()
4596     Remember "0", feature
4597     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4600     doc.ClearSelection2 True
4601     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4603     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4605     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4606     Remember "1", feature
4607     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
4608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4610     doc.ClearSelection2 True
4611     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
4612     If swMajor >= 34 Then
4613         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4615         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4618         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
4620     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4621     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4629     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4630     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4632     doc.ClearSelection2 True
4633     StartSketch "XY", Nothing, 0.0#
4634     p = LocalPoint(0.0#, 0.0#, 0.0#)
4635     q = p
4636     p(0) = p(0) - 0.01#
4637     p(1) = p(1) - 0.015#
4638     q(0) = q(0) + 0.01#
4639     q(1) = q(1) + 0.015#
4640     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4641     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4643     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4644     EndEntity
4645     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4646     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4647     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4649     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4651     doc.SketchManager.InsertSketch True
4652     Set feature = NewestFeature()
4653     Remember "0", feature
4654     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4657     doc.ClearSelection2 True
4658     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4660     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4662     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4663     Remember "1", feature
4664     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
4665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4667     doc.ClearSelection2 True
4668     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
4669     If swMajor >= 34 Then
4670         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4672         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4675         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
4677     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4678     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4686     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4689     doc.ClearSelection2 True
4690     StartSketch "XY", Nothing, 0.0#
4691     p = LocalPoint(0.0#, 0.0#, 0.0#)
4692     q = p
4693     p(0) = p(0) - 0.01#
4694     p(1) = p(1) - 0.015#
4695     q(0) = q(0) + 0.01#
4696     q(1) = q(1) + 0.015#
4697     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4698     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4700     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4701     EndEntity
4702     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4703     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4704     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4706     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4708     doc.SketchManager.InsertSketch True
4709     Set feature = NewestFeature()
4710     Remember "0", feature
4711     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4714     doc.ClearSelection2 True
4715     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4717     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4719     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4720     Remember "1", feature
4721     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
4722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4724     doc.ClearSelection2 True
4725     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
4726     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4727     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4735     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4738     doc.ClearSelection2 True
4739     StartSketch "XY", Nothing, 0.0#
4740     p = LocalPoint(0.0#, 0.0#, 0.0#)
4741     q = p
4742     p(0) = p(0) - 0.01#
4743     p(1) = p(1) - 0.015#
4744     q(0) = q(0) + 0.01#
4745     q(1) = q(1) + 0.015#
4746     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4747     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4749     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4750     EndEntity
4751     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4752     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4753     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4755     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4757     doc.SketchManager.InsertSketch True
4758     Set feature = NewestFeature()
4759     Remember "0", feature
4760     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4763     doc.ClearSelection2 True
4764     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4766     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4768     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4769     Remember "1", feature
4770     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
4771     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4773     doc.ClearSelection2 True
4774     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
4775     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4776     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4784     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4787     doc.ClearSelection2 True
4788     StartSketch "XY", Nothing, 0.0#
4789     p = LocalPoint(0.0#, 0.0#, 0.0#)
4790     q = p
4791     p(0) = p(0) - 0.01#
4792     p(1) = p(1) - 0.015#
4793     q(0) = q(0) + 0.01#
4794     q(1) = q(1) + 0.015#
4795     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4796     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4798     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4799     EndEntity
4800     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4801     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4802     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4804     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4806     doc.SketchManager.InsertSketch True
4807     Set feature = NewestFeature()
4808     Remember "0", feature
4809     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4812     doc.ClearSelection2 True
4813     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4815     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4817     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4818     Remember "1", feature
4819     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
4820     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4822     doc.ClearSelection2 True
4823     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
4825     doc.InsertFeatureShell 0.0015#, False
4826     Set feature = NewestFeature()
4827     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
4829     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
4830     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4838     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4839     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4841     doc.ClearSelection2 True
4842     StartSketch "XY", Nothing, 0.0#
4843     p = LocalPoint(0.0#, 0.0#, 0.0#)
4844     q = p
4845     p(0) = p(0) - 0.01#
4846     p(1) = p(1) - 0.015#
4847     q(0) = q(0) + 0.01#
4848     q(1) = q(1) + 0.015#
4849     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4850     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4852     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4853     EndEntity
4854     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4855     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4856     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4858     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4860     doc.SketchManager.InsertSketch True
4861     Set feature = NewestFeature()
4862     Remember "0", feature
4863     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4866     doc.ClearSelection2 True
4867     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4869     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4871     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4872     Remember "1", feature
4873     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
4874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4876     doc.ClearSelection2 True
4877     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
4879     doc.InsertFeatureShell 0.002#, False
4880     Set feature = NewestFeature()
4881     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
4883     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
4884     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
4895     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4896     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4898     doc.ClearSelection2 True
4899     StartSketch "XY", Nothing, 0.0#
4900     p = LocalPoint(0.0#, 0.0#, 0.0#)
4901     q = LocalPoint(0.06#, 0.04#, 0.0#)
4902     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4903     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4905     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4906     EndEntity
4907     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4908     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4909     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4911     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4913     doc.SketchManager.InsertSketch True
4914     Set feature = NewestFeature()
4915     Remember "0", feature
4916     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4919     doc.ClearSelection2 True
4920     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4922     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4924     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4925     Remember "1", feature
4926     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4929     doc.ClearSelection2 True
4930     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
4931     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4933     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4934     Remember "hole", feature
4935     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
4936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4938     doc.ClearSelection2 True
4939     Set axis1 = WorldAxis(1, 0, 0)
4940     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
4942     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4944     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4946     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
4947     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4949     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
4951     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
4952     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
4963     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4966     doc.ClearSelection2 True
4967     StartSketch "XY", Nothing, 0.0#
4968     p = LocalPoint(0.0#, 0.0#, 0.0#)
4969     q = LocalPoint(0.06#, 0.04#, 0.0#)
4970     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4971     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4973     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4974     EndEntity
4975     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4976     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4977     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4979     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4981     doc.SketchManager.InsertSketch True
4982     Set feature = NewestFeature()
4983     Remember "0", feature
4984     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4985     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4987     doc.ClearSelection2 True
4988     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4990     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4992     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4993     Remember "1", feature
4994     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4997     doc.ClearSelection2 True
4998     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
4999     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5001     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5002     Remember "hole", feature
5003     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5006     doc.ClearSelection2 True
5007     Set axis1 = WorldAxis(1, 0, 0)
5008     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5010     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5012     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5014     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5015     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5017     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5019     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5020     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5029     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5030     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5032     doc.ClearSelection2 True
5033     StartSketch "XY", Nothing, 0.0#
5034     p = LocalPoint(0.0#, 0.0#, 0.0#)
5035     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5036     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5038     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5039     EndEntity
5040     Require segment, "Sketch entity creation failed"
5041     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5043     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5045     doc.SketchManager.InsertSketch True
5046     Set feature = NewestFeature()
5047     Remember "0", feature
5048     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5049     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5051     doc.ClearSelection2 True
5052     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5054     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5056     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5057     Remember "1", feature
5058     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5061     doc.ClearSelection2 True
5062     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5063     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5065     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5066     Remember "hole", feature
5067     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5070     doc.ClearSelection2 True
5071     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5073     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5075     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5076     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5078     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5080     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
5081     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5090     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5093     doc.ClearSelection2 True
5094     StartSketch "XY", Nothing, 0.0#
5095     p = LocalPoint(0.0#, 0.0#, 0.0#)
5096     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5097     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5099     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5100     EndEntity
5101     Require segment, "Sketch entity creation failed"
5102     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5104     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5106     doc.SketchManager.InsertSketch True
5107     Set feature = NewestFeature()
5108     Remember "0", feature
5109     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5112     doc.ClearSelection2 True
5113     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5115     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5117     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5118     Remember "1", feature
5119     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5122     doc.ClearSelection2 True
5123     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5124     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5126     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5127     Remember "hole", feature
5128     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5131     doc.ClearSelection2 True
5132     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5134     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5136     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5137     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5139     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5141     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
5142     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5150     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5153     doc.ClearSelection2 True
5154     StartSketch "XY", Nothing, 0.0#
5155     p = LocalPoint(0.0#, 0.0#, 0.0#)
5156     q = p
5157     p(0) = p(0) - 0.01#
5158     p(1) = p(1) - 0.015#
5159     q(0) = q(0) + 0.01#
5160     q(1) = q(1) + 0.015#
5161     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5162     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5164     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5165     EndEntity
5166     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5167     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5168     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5170     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5172     doc.SketchManager.InsertSketch True
5173     Set feature = NewestFeature()
5174     Remember "0", feature
5175     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5178     doc.ClearSelection2 True
5179     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5181     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5183     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5184     Remember "1", feature
5185     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5188     doc.ClearSelection2 True
5189     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5190     p = LocalPoint(0.0#, 0.015#, 0.005#)
5191     q = p
5192     p(0) = p(0) - 0.0025#
5193     p(1) = p(1) - 0.0025#
5194     q(0) = q(0) + 0.0025#
5195     q(1) = q(1) + 0.0025#
5196     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5197     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5199     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5200     EndEntity
5201     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5202     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5203     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5207     doc.SketchManager.InsertSketch True
5208     Set feature = NewestFeature()
5209     Remember "boss_profile", feature
5210     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5213     doc.ClearSelection2 True
5214     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5216     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5218     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5219     Remember "boss", feature
5220     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5223     doc.ClearSelection2 True
5224     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5226     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5228     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5229     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5231     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5233     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5234     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5242     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5245     doc.ClearSelection2 True
5246     StartSketch "XY", Nothing, 0.0#
5247     p = LocalPoint(0.0#, 0.0#, 0.0#)
5248     q = p
5249     p(0) = p(0) - 0.01#
5250     p(1) = p(1) - 0.015#
5251     q(0) = q(0) + 0.01#
5252     q(1) = q(1) + 0.015#
5253     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5254     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5256     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5257     EndEntity
5258     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5259     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5260     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5262     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5264     doc.SketchManager.InsertSketch True
5265     Set feature = NewestFeature()
5266     Remember "0", feature
5267     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5270     doc.ClearSelection2 True
5271     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5273     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5275     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5276     Remember "1", feature
5277     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5278     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5280     doc.ClearSelection2 True
5281     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5282     p = LocalPoint(0.0#, 0.015#, 0.005#)
5283     q = p
5284     p(0) = p(0) - 0.003#
5285     p(1) = p(1) - 0.0025#
5286     q(0) = q(0) + 0.003#
5287     q(1) = q(1) + 0.0025#
5288     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5289     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5291     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5292     EndEntity
5293     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5294     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5295     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5297     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5299     doc.SketchManager.InsertSketch True
5300     Set feature = NewestFeature()
5301     Remember "boss_profile", feature
5302     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5305     doc.ClearSelection2 True
5306     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5308     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5310     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5311     Remember "boss", feature
5312     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5315     doc.ClearSelection2 True
5316     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5318     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5320     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5321     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5323     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5325     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5326     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
5335     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
5336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5338     doc.ClearSelection2 True
5339     StartSketch "XY", Nothing, 0.0#
5340     p = LocalPoint(0.0#, 0.0#, 0.0#)
5341     q = LocalPoint(0.03#, 0.0#, 0.0#)
5342     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5343     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5345     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5346     EndEntity
5347     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5349     segment.ConstructionGeometry = False
5350     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5351     p = LocalPoint(0.03#, 0.0#, 0.0#)
5352     q = LocalPoint(0.04#, 0.01#, 0.0#)
5353     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
5354     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
5355     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
5357     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
5358     EndEntity
5359     Require segment, "Sketch entity creation failed"
5360     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
5361     p = LocalPoint(0.04#, 0.01#, 0.0#)
5362     q = LocalPoint(0.04#, 0.03#, 0.0#)
5363     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5364     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5366     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5367     EndEntity
5368     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5370     segment.ConstructionGeometry = False
5371     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5373     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5375     doc.SketchManager.InsertSketch True
5376     Set feature = NewestFeature()
5377     Remember "path", feature
5378     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5381     doc.ClearSelection2 True
5382     StartSketch "YZ", Nothing, 0.0#
5383     p = LocalPoint(0.0#, 0.0#, 0.0#)
5384     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
5385     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5387     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
5388     EndEntity
5389     Require segment, "Sketch entity creation failed"
5390     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5392     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5394     doc.SketchManager.InsertSketch True
5395     Set feature = NewestFeature()
5396     Remember "profile", feature
5397     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5400     doc.ClearSelection2 True
5401     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5403     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5404     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5406     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5408     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5409     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
5418     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
5419     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5421     doc.ClearSelection2 True
5422     StartSketch "XY", Nothing, 0.0#
5423     p = LocalPoint(0.0#, 0.0#, 0.0#)
5424     q = LocalPoint(0.03#, 0.0#, 0.0#)
5425     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5426     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5428     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5429     EndEntity
5430     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5432     segment.ConstructionGeometry = False
5433     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5434     p = LocalPoint(0.03#, 0.0#, 0.0#)
5435     q = LocalPoint(0.04#, 0.01#, 0.0#)
5436     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
5437     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
5438     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
5440     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
5441     EndEntity
5442     Require segment, "Sketch entity creation failed"
5443     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
5444     p = LocalPoint(0.04#, 0.01#, 0.0#)
5445     q = LocalPoint(0.04#, 0.03#, 0.0#)
5446     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5447     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5449     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5450     EndEntity
5451     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5453     segment.ConstructionGeometry = False
5454     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5456     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5458     doc.SketchManager.InsertSketch True
5459     Set feature = NewestFeature()
5460     Remember "path", feature
5461     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5464     doc.ClearSelection2 True
5465     StartSketch "YZ", Nothing, 0.0#
5466     p = LocalPoint(0.0#, 0.0#, 0.0#)
5467     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
5468     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5470     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
5471     EndEntity
5472     Require segment, "Sketch entity creation failed"
5473     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5475     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5477     doc.SketchManager.InsertSketch True
5478     Set feature = NewestFeature()
5479     Remember "profile", feature
5480     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5483     doc.ClearSelection2 True
5484     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5486     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5487     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5489     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5491     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5492     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5501     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
5502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5504     doc.ClearSelection2 True
5505     StartSketch "XY", Nothing, 0.0#
5506     p = LocalPoint(0.0#, 0.0#, 0.0#)
5507     q = p
5508     p(0) = p(0) - 0.01#
5509     p(1) = p(1) - 0.01#
5510     q(0) = q(0) + 0.01#
5511     q(1) = q(1) + 0.01#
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
5525     Remember "bottom", feature
5526     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
5527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5529     doc.ClearSelection2 True
5530     StartSketch "XY", Nothing, 0.03#
5531     p = LocalPoint(0.0#, 0.0#, 0.03#)
5532     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5533     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5535     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5536     EndEntity
5537     Require segment, "Sketch entity creation failed"
5538     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5540     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5542     doc.SketchManager.InsertSketch True
5543     Set feature = NewestFeature()
5544     Remember "top", feature
5545     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
5546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5548     doc.ClearSelection2 True
5549     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5551     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
5552     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5554     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
5556     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
5557     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5566     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
5567     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5569     doc.ClearSelection2 True
5570     StartSketch "XY", Nothing, 0.0#
5571     p = LocalPoint(0.0#, 0.0#, 0.0#)
5572     q = p
5573     p(0) = p(0) - 0.01#
5574     p(1) = p(1) - 0.01#
5575     q(0) = q(0) + 0.01#
5576     q(1) = q(1) + 0.01#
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
5590     Remember "bottom", feature
5591     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
5592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5594     doc.ClearSelection2 True
5595     StartSketch "XY", Nothing, 0.04#
5596     p = LocalPoint(0.0#, 0.0#, 0.04#)
5597     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5598     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5600     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5601     EndEntity
5602     Require segment, "Sketch entity creation failed"
5603     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5605     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5607     doc.SketchManager.InsertSketch True
5608     Set feature = NewestFeature()
5609     Remember "top", feature
5610     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
5611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5613     doc.ClearSelection2 True
5614     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5616     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
5617     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5619     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
5621     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
5622     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
5631     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
5632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5634     doc.ClearSelection2 True
5635     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
5637     Set feature = doc.FirstFeature()
5638     Remember "0", feature
5639     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
5640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5642     doc.ClearSelection2 True
5643     StartSketch "XY", Nothing, 0.0#
5644     p = LocalPoint(0.0#, 0.0#, 0.0#)
5645     q = p
5646     p(0) = p(0) - 0.01#
5647     p(1) = p(1) - 0.015#
5648     q(0) = q(0) + 0.01#
5649     q(1) = q(1) + 0.015#
5650     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5651     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5653     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5654     EndEntity
5655     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5656     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5657     Set widthDimension = lastDimension
5658     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5660     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5662     doc.SketchManager.InsertSketch True
5663     Set feature = NewestFeature()
5664     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
5665     Set widthDimension = Nothing
5666     Remember "1", feature
5667     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5670     doc.ClearSelection2 True
5671     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5673     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5675     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5676     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
5678     Set display = feature.GetFirstDisplayDimension()
5679     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
5681     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
5682     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
5691     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
5692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5694     doc.ClearSelection2 True
5695     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
5697     Set feature = doc.FirstFeature()
5698     Remember "0", feature
5699     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
5700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5702     doc.ClearSelection2 True
5703     StartSketch "XY", Nothing, 0.0#
5704     p = LocalPoint(0.0#, 0.0#, 0.0#)
5705     q = p
5706     p(0) = p(0) - 0.0125#
5707     p(1) = p(1) - 0.015#
5708     q(0) = q(0) + 0.0125#
5709     q(1) = q(1) + 0.015#
5710     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5711     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5713     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5714     EndEntity
5715     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5716     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5717     Set widthDimension = lastDimension
5718     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5720     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5722     doc.SketchManager.InsertSketch True
5723     Set feature = NewestFeature()
5724     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
5725     Set widthDimension = Nothing
5726     Remember "1", feature
5727     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5728     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5730     doc.ClearSelection2 True
5731     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5733     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5735     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5736     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
5738     Set display = feature.GetFirstDisplayDimension()
5739     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
5741     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
5742     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
5749     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
5750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5752     doc.ClearSelection2 True
5753     StartSketch "XY", Nothing, 0.015#
5754     p = LocalPoint(0.0#, 0.0#, 0.015#)
5755     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5756     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5758     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5759     EndEntity
5760     Require segment, "Sketch entity creation failed"
5761     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5763     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5765     doc.SketchManager.InsertSketch True
5766     Set feature = NewestFeature()
5767     Remember "0", feature
5768     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5769     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5771     doc.ClearSelection2 True
5772     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5774     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5776     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5777     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
5784     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
5785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5787     doc.ClearSelection2 True
5788     StartSketch "XY", Nothing, 0.02#
5789     p = LocalPoint(0.0#, 0.0#, 0.02#)
5790     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5791     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5793     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5794     EndEntity
5795     Require segment, "Sketch entity creation failed"
5796     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5798     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5800     doc.SketchManager.InsertSketch True
5801     Set feature = NewestFeature()
5802     Remember "0", feature
5803     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5806     doc.ClearSelection2 True
5807     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5809     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5811     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5812     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
5820     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
5821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5823     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5825     doc.SketchManager.Insert3DSketch True
5826     p = Array(0.0#, 0.0#, 0.0#)
5827     q = Array(0.02#, 0.0#, 0.0#)
5828     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5829     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5831     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5832     EndEntity
5833     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5835     segment.ConstructionGeometry = False
5836     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5837     p = Array(0.02#, 0.0#, 0.0#)
5838     q = Array(0.02#, 0.02#, 0.01#)
5839     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5840     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5842     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5843     EndEntity
5844     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5846     segment.ConstructionGeometry = False
5847     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5849     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5851     doc.SketchManager.Insert3DSketch True
5852     Set feature = NewestFeature()
5853     Remember "path", feature
5854     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5855     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5857     doc.ClearSelection2 True
5858     StartSketch "YZ", Nothing, 0.0#
5859     p = LocalPoint(0.0#, 0.0#, 0.0#)
5860     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
5861     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5863     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
5864     EndEntity
5865     Require segment, "Sketch entity creation failed"
5866     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5868     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5870     doc.SketchManager.InsertSketch True
5871     Set feature = NewestFeature()
5872     Remember "profile", feature
5873     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5876     doc.ClearSelection2 True
5877     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5879     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5880     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5882     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5884     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5885     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
5893     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
5894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5896     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5898     doc.SketchManager.Insert3DSketch True
5899     p = Array(0.0#, 0.0#, 0.0#)
5900     q = Array(0.02#, 0.0#, 0.0#)
5901     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5902     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5904     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5905     EndEntity
5906     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5908     segment.ConstructionGeometry = False
5909     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5910     p = Array(0.02#, 0.0#, 0.0#)
5911     q = Array(0.02#, 0.02#, 0.015#)
5912     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5913     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5915     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5916     EndEntity
5917     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5919     segment.ConstructionGeometry = False
5920     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5922     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5924     doc.SketchManager.Insert3DSketch True
5925     Set feature = NewestFeature()
5926     Remember "path", feature
5927     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5928     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5930     doc.ClearSelection2 True
5931     StartSketch "YZ", Nothing, 0.0#
5932     p = LocalPoint(0.0#, 0.0#, 0.0#)
5933     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
5934     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5936     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
5937     EndEntity
5938     Require segment, "Sketch entity creation failed"
5939     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5941     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5943     doc.SketchManager.InsertSketch True
5944     Set feature = NewestFeature()
5945     Remember "profile", feature
5946     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5949     doc.ClearSelection2 True
5950     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5952     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5953     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5955     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5957     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5958     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5967     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5970     doc.ClearSelection2 True
5971     StartSketch "XY", Nothing, 0.0#
5972     p = LocalPoint(0.0#, 0.0#, 0.0#)
5973     q = p
5974     p(0) = p(0) - 0.01#
5975     p(1) = p(1) - 0.015#
5976     q(0) = q(0) + 0.01#
5977     q(1) = q(1) + 0.015#
5978     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5979     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5981     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5982     EndEntity
5983     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5984     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5985     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5987     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5989     doc.SketchManager.InsertSketch True
5990     Set feature = NewestFeature()
5991     Remember "0", feature
5992     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5993     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5995     doc.ClearSelection2 True
5996     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5998     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6000     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6001     Remember "1", feature
6002     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6005     doc.ClearSelection2 True
6006     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6008     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6010     doc.GraphicsRedraw2
6011     Set feature = lastFeature
6012     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6021     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6024     doc.ClearSelection2 True
6025     StartSketch "XY", Nothing, 0.0#
6026     p = LocalPoint(0.0#, 0.0#, 0.0#)
6027     q = p
6028     p(0) = p(0) - 0.01#
6029     p(1) = p(1) - 0.015#
6030     q(0) = q(0) + 0.01#
6031     q(1) = q(1) + 0.015#
6032     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6033     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6035     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6036     EndEntity
6037     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6038     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6039     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6041     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6043     doc.SketchManager.InsertSketch True
6044     Set feature = NewestFeature()
6045     Remember "0", feature
6046     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6049     doc.ClearSelection2 True
6050     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6052     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6054     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6055     Remember "1", feature
6056     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6059     doc.ClearSelection2 True
6060     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6062     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6064     doc.GraphicsRedraw2
6065     Set feature = lastFeature
6066     Remember "2", feature
6067     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
6068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6070     doc.ClearSelection2 True
6071     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6073     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6075     doc.GraphicsRedraw2
6076     Set feature = lastFeature
6077     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6084     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6085     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6087     doc.ClearSelection2 True
6088     StartSketch "XY", Nothing, 0.0#
6089     p = LocalPoint(0.0#, 0.0#, 0.0#)
6090     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6091     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6093     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6094     EndEntity
6095     Require segment, "Sketch entity creation failed"
6096     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6098     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6100     doc.SketchManager.InsertSketch True
6101     Set feature = NewestFeature()
6102     Remember "0", feature
6103     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6106     doc.ClearSelection2 True
6107     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6109     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6111     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6112     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6120     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6123     doc.ClearSelection2 True
6124     StartSketch "XY", Nothing, 0.0#
6125     p = LocalPoint(0.0#, 0.0#, 0.0#)
6126     q = LocalPoint(0.1#, 0.06#, 0.0#)
6127     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6128     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6130     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6131     EndEntity
6132     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6133     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6134     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6136     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6138     doc.SketchManager.InsertSketch True
6139     Set feature = NewestFeature()
6140     Remember "0", feature
6141     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6144     doc.ClearSelection2 True
6145     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6146     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6154     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6157     doc.ClearSelection2 True
6158     StartSketch "XY", Nothing, 0.0#
6159     p = LocalPoint(0.0#, 0.0#, 0.0#)
6160     q = LocalPoint(0.1#, 0.06#, 0.0#)
6161     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6162     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6164     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6165     EndEntity
6166     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6167     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6168     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6170     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6172     doc.SketchManager.InsertSketch True
6173     Set feature = NewestFeature()
6174     Remember "0", feature
6175     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6178     doc.ClearSelection2 True
6179     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
6180     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6189     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6192     doc.ClearSelection2 True
6193     StartSketch "XY", Nothing, 0.0#
6194     p = LocalPoint(0.0#, 0.0#, 0.0#)
6195     q = LocalPoint(0.1#, 0.06#, 0.0#)
6196     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6197     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6199     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6200     EndEntity
6201     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6202     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6203     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6207     doc.SketchManager.InsertSketch True
6208     Set feature = NewestFeature()
6209     Remember "0", feature
6210     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6213     doc.ClearSelection2 True
6214     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6215     Remember "1", feature
6216     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6219     doc.ClearSelection2 True
6220     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6221     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6222     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6231     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6232     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6234     doc.ClearSelection2 True
6235     StartSketch "XY", Nothing, 0.0#
6236     p = LocalPoint(0.0#, 0.0#, 0.0#)
6237     q = LocalPoint(0.1#, 0.06#, 0.0#)
6238     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6239     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6241     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6242     EndEntity
6243     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6244     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6245     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6247     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6249     doc.SketchManager.InsertSketch True
6250     Set feature = NewestFeature()
6251     Remember "0", feature
6252     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6255     doc.ClearSelection2 True
6256     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6257     Remember "1", feature
6258     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6261     doc.ClearSelection2 True
6262     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6263     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6264     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6273     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6276     doc.ClearSelection2 True
6277     StartSketch "XY", Nothing, 0.0#
6278     p = LocalPoint(0.0#, 0.0#, 0.0#)
6279     q = LocalPoint(0.1#, 0.06#, 0.0#)
6280     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6281     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6283     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6284     EndEntity
6285     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6286     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6287     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6289     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6291     doc.SketchManager.InsertSketch True
6292     Set feature = NewestFeature()
6293     Remember "0", feature
6294     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6297     doc.ClearSelection2 True
6298     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6299     Remember "1", feature
6300     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6303     doc.ClearSelection2 True
6304     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6305     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6306     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6315     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6318     doc.ClearSelection2 True
6319     StartSketch "XY", Nothing, 0.0#
6320     p = LocalPoint(0.0#, 0.0#, 0.0#)
6321     q = LocalPoint(0.1#, 0.06#, 0.0#)
6322     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6323     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6325     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6326     EndEntity
6327     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6328     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6329     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6331     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6333     doc.SketchManager.InsertSketch True
6334     Set feature = NewestFeature()
6335     Remember "0", feature
6336     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6339     doc.ClearSelection2 True
6340     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6341     Remember "1", feature
6342     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6345     doc.ClearSelection2 True
6346     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6347     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6348     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6357     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6360     doc.ClearSelection2 True
6361     StartSketch "XY", Nothing, 0.0#
6362     p = LocalPoint(0.0#, 0.0#, 0.0#)
6363     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
6378     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6381     doc.ClearSelection2 True
6382     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6383     Remember "1", feature
6384     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6385     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6387     doc.ClearSelection2 True
6388     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6389     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
6390     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
6400     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6403     doc.ClearSelection2 True
6404     StartSketch "XY", Nothing, 0.0#
6405     p = LocalPoint(0.0#, 0.0#, 0.0#)
6406     q = LocalPoint(0.1#, 0.06#, 0.0#)
6407     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6408     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6410     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6411     EndEntity
6412     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6413     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6414     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6416     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6418     doc.SketchManager.InsertSketch True
6419     Set feature = NewestFeature()
6420     Remember "0", feature
6421     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6424     doc.ClearSelection2 True
6425     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6426     Remember "1", feature
6427     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6430     doc.ClearSelection2 True
6431     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6432     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
6433     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6434     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
6444     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6447     doc.ClearSelection2 True
6448     StartSketch "XY", Nothing, 0.0#
6449     p = LocalPoint(0.0#, 0.0#, 0.0#)
6450     q = LocalPoint(0.1#, 0.06#, 0.0#)
6451     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6452     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6454     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6455     EndEntity
6456     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6457     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6458     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6460     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6462     doc.SketchManager.InsertSketch True
6463     Set feature = NewestFeature()
6464     Remember "0", feature
6465     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6466     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6468     doc.ClearSelection2 True
6469     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6470     Remember "1", feature
6471     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6474     doc.ClearSelection2 True
6475     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6476     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
6477     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6478     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6487     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6490     doc.ClearSelection2 True
6491     StartSketch "XY", Nothing, 0.0#
6492     p = LocalPoint(0.0#, 0.0#, 0.0#)
6493     q = LocalPoint(0.1#, 0.06#, 0.0#)
6494     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6495     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6497     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6498     EndEntity
6499     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6500     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6501     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6503     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6505     doc.SketchManager.InsertSketch True
6506     Set feature = NewestFeature()
6507     Remember "0", feature
6508     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6511     doc.ClearSelection2 True
6512     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6513     Remember "1", feature
6514     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6517     doc.ClearSelection2 True
6518     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6519     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
6520     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6533     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6536     doc.ClearSelection2 True
6537     StartSketch "XY", Nothing, 0.0#
6538     p = LocalPoint(0.0#, 0.0#, 0.0#)
6539     q = LocalPoint(0.1#, 0.06#, 0.0#)
6540     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6541     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6543     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6544     EndEntity
6545     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6546     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6547     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6549     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6551     doc.SketchManager.InsertSketch True
6552     Set feature = NewestFeature()
6553     Remember "0", feature
6554     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6557     doc.ClearSelection2 True
6558     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6559     Remember "1", feature
6560     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6561     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6563     doc.ClearSelection2 True
6564     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6565     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6566     Set flangeEdges(0) = segment
6567     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6568     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6569     Set flangeEdges(1) = segment
6570     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6571     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6572     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
6573     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6582     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6585     doc.ClearSelection2 True
6586     StartSketch "XY", Nothing, 0.0#
6587     p = LocalPoint(0.0#, 0.0#, 0.0#)
6588     q = LocalPoint(0.1#, 0.06#, 0.0#)
6589     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6590     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6592     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6593     EndEntity
6594     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6595     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6596     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6598     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6600     doc.SketchManager.InsertSketch True
6601     Set feature = NewestFeature()
6602     Remember "0", feature
6603     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6606     doc.ClearSelection2 True
6607     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6608     Remember "1", feature
6609     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6612     doc.ClearSelection2 True
6613     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6614     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6615     Set flangeEdges(0) = segment
6616     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6617     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6618     Set flangeEdges(1) = segment
6619     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6620     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6621     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
6622     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6631     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6634     doc.ClearSelection2 True
6635     StartSketch "XY", Nothing, 0.0#
6636     p = LocalPoint(0.0#, 0.0#, 0.0#)
6637     q = LocalPoint(0.1#, 0.06#, 0.0#)
6638     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6639     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6641     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6642     EndEntity
6643     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6644     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6645     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6647     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6649     doc.SketchManager.InsertSketch True
6650     Set feature = NewestFeature()
6651     Remember "0", feature
6652     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6655     doc.ClearSelection2 True
6656     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6657     Remember "1", feature
6658     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6661     doc.ClearSelection2 True
6662     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6663     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6664     Set flangeEdges(0) = segment
6665     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6666     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6667     Set flangeEdges(1) = segment
6668     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6669     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6670     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
6671     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6680     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6683     doc.ClearSelection2 True
6684     StartSketch "XY", Nothing, 0.0#
6685     p = LocalPoint(0.0#, 0.0#, 0.0#)
6686     q = LocalPoint(0.1#, 0.06#, 0.0#)
6687     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6688     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6690     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6691     EndEntity
6692     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6693     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6694     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6696     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6698     doc.SketchManager.InsertSketch True
6699     Set feature = NewestFeature()
6700     Remember "0", feature
6701     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6704     doc.ClearSelection2 True
6705     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6706     Remember "1", feature
6707     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6710     doc.ClearSelection2 True
6711     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6712     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6713     Set flangeEdges(0) = segment
6714     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6715     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6716     Set flangeEdges(1) = segment
6717     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6718     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6719     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
6720     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6729     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6732     doc.ClearSelection2 True
6733     StartSketch "XY", Nothing, 0.0#
6734     p = LocalPoint(0.0#, 0.0#, 0.0#)
6735     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
6749     Remember "0", feature
6750     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6753     doc.ClearSelection2 True
6754     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6755     Remember "1", feature
6756     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6759     doc.ClearSelection2 True
6760     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6761     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6762     Set flangeEdges(0) = segment
6763     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6764     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6765     Set flangeEdges(1) = segment
6766     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6767     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
6768     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
6769     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6778     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6781     doc.ClearSelection2 True
6782     StartSketch "XY", Nothing, 0.0#
6783     p = LocalPoint(0.0#, 0.0#, 0.0#)
6784     q = LocalPoint(0.1#, 0.06#, 0.0#)
6785     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6786     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6788     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6789     EndEntity
6790     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6791     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6792     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6794     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6796     doc.SketchManager.InsertSketch True
6797     Set feature = NewestFeature()
6798     Remember "0", feature
6799     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6802     doc.ClearSelection2 True
6803     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6804     Remember "1", feature
6805     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6808     doc.ClearSelection2 True
6809     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6810     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6811     Set flangeEdges(0) = segment
6812     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6813     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6814     Set flangeEdges(1) = segment
6815     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6816     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
6817     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
6818     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6827     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6830     doc.ClearSelection2 True
6831     StartSketch "XY", Nothing, 0.0#
6832     p = LocalPoint(0.0#, 0.0#, 0.0#)
6833     q = LocalPoint(0.1#, 0.06#, 0.0#)
6834     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6835     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6837     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6838     EndEntity
6839     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6840     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6841     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6843     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6845     doc.SketchManager.InsertSketch True
6846     Set feature = NewestFeature()
6847     Remember "0", feature
6848     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6851     doc.ClearSelection2 True
6852     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6853     Remember "1", feature
6854     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6855     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6857     doc.ClearSelection2 True
6858     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6859     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6860     Remember "2", feature
6861     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6864     doc.ClearSelection2 True
6865     p = Array(0.05#, 0.06#, 0.022#)
6866     p(2) = FlangeTop(p(2), 2, 1)
6867     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1)
6868     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6877     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6880     doc.ClearSelection2 True
6881     StartSketch "XY", Nothing, 0.0#
6882     p = LocalPoint(0.0#, 0.0#, 0.0#)
6883     q = LocalPoint(0.1#, 0.06#, 0.0#)
6884     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6885     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6887     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6888     EndEntity
6889     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6890     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6891     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6893     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6895     doc.SketchManager.InsertSketch True
6896     Set feature = NewestFeature()
6897     Remember "0", feature
6898     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6901     doc.ClearSelection2 True
6902     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6903     Remember "1", feature
6904     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6907     doc.ClearSelection2 True
6908     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6909     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6910     Remember "2", feature
6911     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6914     doc.ClearSelection2 True
6915     p = Array(0.05#, 0.06#, 0.022#)
6916     p(2) = FlangeTop(p(2), 2, 1)
6917     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1)
6918     Remember "3", feature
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
6939     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6942     doc.ClearSelection2 True
6943     StartSketch "XY", Nothing, 0.0#
6944     p = LocalPoint(0.0#, 0.0#, 0.0#)
6945     q = LocalPoint(0.1#, 0.06#, 0.0#)
6946     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6947     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6949     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6950     EndEntity
6951     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6952     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6953     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6955     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6957     doc.SketchManager.InsertSketch True
6958     Set feature = NewestFeature()
6959     Remember "0", feature
6960     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6963     doc.ClearSelection2 True
6964     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6965     Remember "1", feature
6966     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6967     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6969     doc.ClearSelection2 True
6970     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6971     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6972     Remember "2", feature
6973     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6976     doc.ClearSelection2 True
6977     p = Array(0.05#, 0.06#, 0.022#)
6978     p(2) = FlangeTop(p(2), 2, 1)
6979     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1)
6980     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6989     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6992     doc.ClearSelection2 True
6993     StartSketch "XY", Nothing, 0.0#
6994     p = LocalPoint(0.0#, 0.0#, 0.0#)
6995     q = LocalPoint(0.1#, 0.06#, 0.0#)
6996     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6997     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6999     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7000     EndEntity
7001     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7002     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7003     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7005     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7007     doc.SketchManager.InsertSketch True
7008     Set feature = NewestFeature()
7009     Remember "0", feature
7010     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7013     doc.ClearSelection2 True
7014     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7015     Remember "1", feature
7016     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7019     doc.ClearSelection2 True
7020     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7021     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7022     Remember "2", feature
7023     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7024     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7026     doc.ClearSelection2 True
7027     p = Array(0.05#, 0.06#, 0.022#)
7028     p(2) = FlangeTop(p(2), 2, 1)
7029     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1)
7030     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7039     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7042     doc.ClearSelection2 True
7043     StartSketch "XY", Nothing, 0.0#
7044     p = LocalPoint(0.0#, 0.0#, 0.0#)
7045     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
7059     Remember "0", feature
7060     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7061     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7063     doc.ClearSelection2 True
7064     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7065     Remember "1", feature
7066     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7069     doc.ClearSelection2 True
7070     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7071     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7072     Set flangeEdges(0) = segment
7073     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7074     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7075     Set flangeEdges(1) = segment
7076     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7077     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7078     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7079     Remember "2", feature
7080     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7083     doc.ClearSelection2 True
7084     Set feature = FoldedFlatPattern()
7085     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7094     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7097     doc.ClearSelection2 True
7098     StartSketch "XY", Nothing, 0.0#
7099     p = LocalPoint(0.0#, 0.0#, 0.0#)
7100     q = LocalPoint(0.1#, 0.06#, 0.0#)
7101     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7102     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7104     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7105     EndEntity
7106     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7107     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7108     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7110     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7112     doc.SketchManager.InsertSketch True
7113     Set feature = NewestFeature()
7114     Remember "0", feature
7115     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7118     doc.ClearSelection2 True
7119     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7120     Remember "1", feature
7121     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7124     doc.ClearSelection2 True
7125     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7126     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
7127     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7136     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7139     doc.ClearSelection2 True
7140     StartSketch "XY", Nothing, 0.0#
7141     p = LocalPoint(0.0#, 0.0#, 0.0#)
7142     q = LocalPoint(0.1#, 0.06#, 0.0#)
7143     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7144     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7146     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7147     EndEntity
7148     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7149     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7150     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7152     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7154     doc.SketchManager.InsertSketch True
7155     Set feature = NewestFeature()
7156     Remember "0", feature
7157     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7160     doc.ClearSelection2 True
7161     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7162     Remember "1", feature
7163     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7166     doc.ClearSelection2 True
7167     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7168     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7169     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7178     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7181     doc.ClearSelection2 True
7182     StartSketch "XY", Nothing, 0.0#
7183     p = LocalPoint(0.0#, 0.0#, 0.0#)
7184     q = LocalPoint(0.1#, 0.06#, 0.0#)
7185     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7186     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7188     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7189     EndEntity
7190     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7191     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7192     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7194     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7196     doc.SketchManager.InsertSketch True
7197     Set feature = NewestFeature()
7198     Remember "0", feature
7199     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7202     doc.ClearSelection2 True
7203     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7204     Remember "1", feature
7205     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7208     doc.ClearSelection2 True
7209     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7210     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7211     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7220     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7223     doc.ClearSelection2 True
7224     StartSketch "XY", Nothing, 0.0#
7225     p = LocalPoint(0.0#, 0.0#, 0.0#)
7226     q = LocalPoint(0.1#, 0.06#, 0.0#)
7227     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7228     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7230     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7231     EndEntity
7232     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7233     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7234     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7236     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7238     doc.SketchManager.InsertSketch True
7239     Set feature = NewestFeature()
7240     Remember "0", feature
7241     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7244     doc.ClearSelection2 True
7245     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7246     Remember "1", feature
7247     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7250     doc.ClearSelection2 True
7251     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7252     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
7253     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7261     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7264     doc.ClearSelection2 True
7265     StartSketch "XY", Nothing, 0.0#
7266     p = LocalPoint(0.0#, 0.0#, 0.0#)
7267     q = LocalPoint(0.1#, 0.06#, 0.0#)
7268     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7269     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7271     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7272     EndEntity
7273     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7274     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7275     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7277     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7279     doc.SketchManager.InsertSketch True
7280     Set feature = NewestFeature()
7281     Remember "0", feature
7282     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7283     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7285     doc.ClearSelection2 True
7286     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7287     Remember "1", feature
7288     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7291     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7293     doc.ClearSelection2 True
7294     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7295     Set feature = BreakCornerFeature(0.003#)
7296     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7304     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7307     doc.ClearSelection2 True
7308     StartSketch "XY", Nothing, 0.0#
7309     p = LocalPoint(0.0#, 0.0#, 0.0#)
7310     q = LocalPoint(0.1#, 0.06#, 0.0#)
7311     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7312     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7314     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7315     EndEntity
7316     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7317     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7318     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7320     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7322     doc.SketchManager.InsertSketch True
7323     Set feature = NewestFeature()
7324     Remember "0", feature
7325     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7328     doc.ClearSelection2 True
7329     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7330     Remember "1", feature
7331     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7334     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7336     doc.ClearSelection2 True
7337     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7338     Set feature = BreakCornerFeature(0.005#)
7339     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7347     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7350     doc.ClearSelection2 True
7351     StartSketch "XY", Nothing, 0.0#
7352     p = LocalPoint(0.0#, 0.0#, 0.0#)
7353     q = LocalPoint(0.1#, 0.06#, 0.0#)
7354     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7355     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7357     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7358     EndEntity
7359     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7360     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7361     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7363     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7365     doc.SketchManager.InsertSketch True
7366     Set feature = NewestFeature()
7367     Remember "0", feature
7368     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7369     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7371     doc.ClearSelection2 True
7372     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7373     Remember "1", feature
7374     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7377     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7379     doc.ClearSelection2 True
7380     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
7381     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
7382     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
7383     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
7384     Set feature = BreakCornerFeature(0.003#)
7385     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7394     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7397     doc.ClearSelection2 True
7398     StartSketch "XY", Nothing, 0.0#
7399     p = LocalPoint(0.0#, 0.0#, 0.0#)
7400     q = LocalPoint(0.1#, 0.06#, 0.0#)
7401     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7402     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7404     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7405     EndEntity
7406     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7407     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7408     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7410     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7412     doc.SketchManager.InsertSketch True
7413     Set feature = NewestFeature()
7414     Remember "0", feature
7415     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7418     doc.ClearSelection2 True
7419     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7420     Remember "1", feature
7421     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7424     doc.ClearSelection2 True
7425     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7426     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7428     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7429     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7440     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7443     doc.ClearSelection2 True
7444     StartSketch "XY", Nothing, 0.0#
7445     p = LocalPoint(0.0#, 0.0#, 0.0#)
7446     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
7461     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7462     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7464     doc.ClearSelection2 True
7465     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7466     Remember "1", feature
7467     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7470     doc.ClearSelection2 True
7471     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7472     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7474     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7475     Remember "hole", feature
7476     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7479     doc.ClearSelection2 True
7480     Set axis1 = WorldAxis(1, 0, 0)
7481     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7483     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7485     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7487     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7488     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7490     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7492     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
7493     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
7531     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7534     doc.ClearSelection2 True
7535     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7536     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7538     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7539     Remember "hole", feature
7540     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7541     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7543     doc.ClearSelection2 True
7544     Set axis1 = WorldAxis(1, 0, 0)
7545     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7547     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7549     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7551     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7552     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7554     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7556     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
7557     Remember "pattern", feature
7558     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
7559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7561     doc.ClearSelection2 True
7562     Set feature = ReferencePlane("YZ", 0.05#)
7563     Remember "4", feature
7564     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
7565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7567     doc.ClearSelection2 True
7568     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
7570     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7572     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7573     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7575     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
7576     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7578     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7580     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7581     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7592     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7595     doc.ClearSelection2 True
7596     StartSketch "XY", Nothing, 0.0#
7597     p = LocalPoint(0.0#, 0.0#, 0.0#)
7598     q = LocalPoint(0.1#, 0.06#, 0.0#)
7599     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7600     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7602     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7603     EndEntity
7604     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7605     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7606     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7608     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7610     doc.SketchManager.InsertSketch True
7611     Set feature = NewestFeature()
7612     Remember "0", feature
7613     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7614     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7616     doc.ClearSelection2 True
7617     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7618     Remember "1", feature
7619     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7622     doc.ClearSelection2 True
7623     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7624     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7626     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7627     Remember "hole", feature
7628     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7629     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7631     doc.ClearSelection2 True
7632     Set axis1 = WorldAxis(1, 0, 0)
7633     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7635     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7637     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7639     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7640     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7642     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7644     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
7645     Remember "pattern", feature
7646     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
7647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7649     doc.ClearSelection2 True
7650     Set feature = ReferencePlane("YZ", 0.05#)
7651     Remember "4", feature
7652     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
7653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7655     doc.ClearSelection2 True
7656     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
7658     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7660     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7661     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7663     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
7664     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7666     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7668     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7669     Remember "5", feature
7670     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7673     doc.ClearSelection2 True
7674     Set feature = FoldedFlatPattern()
7675     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
7681     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7684     doc.ClearSelection2 True
7685     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7686     Set feature = InsertComponent("P01a", "block", transform, True)
7687     Remember "0", feature
7688     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7691     doc.ClearSelection2 True
7692     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7693     Set feature = InsertComponent("P02a", "ring", transform, False)
7694     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
7700     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7703     doc.ClearSelection2 True
7704     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7705     Set feature = InsertComponent("P01a", "block", transform, True)
7706     Remember "0", feature
7707     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7710     doc.ClearSelection2 True
7711     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7712     Set feature = InsertComponent("P02a", "ring", transform, False)
7713     Remember "1", feature
7714     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
7715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7717     doc.ClearSelection2 True
7718     Set feature = components("block")
7719     Ground feature, False
7720     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
7726     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7727     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7729     doc.ClearSelection2 True
7730     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7731     Set feature = InsertComponent("P01a", "block", transform, True)
7732     Remember "0", feature
7733     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7736     doc.ClearSelection2 True
7737     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7738     Set feature = InsertComponent("P02a", "ring", transform, False)
7739     Remember "1", feature
7740     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
7741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7743     doc.ClearSelection2 True
7744     Set feature = components("ring")
7745     Ground feature, True
7746     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
7752     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7755     doc.ClearSelection2 True
7756     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7757     Set feature = InsertComponent("P01a", "block", transform, True)
7758     Remember "0", feature
7759     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7762     doc.ClearSelection2 True
7763     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7764     Set feature = InsertComponent("P02a", "ring", transform, False)
7765     Remember "1", feature
7766     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
7767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7769     doc.ClearSelection2 True
7770     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
7772     feature.Visible = 0
7773     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
7779     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7782     doc.ClearSelection2 True
7783     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7784     Set feature = InsertComponent("P01a", "block", transform, True)
7785     Remember "0", feature
7786     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7789     doc.ClearSelection2 True
7790     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7791     Set feature = InsertComponent("P02a", "ring", transform, False)
7792     Remember "1", feature
7793     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
7794     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7796     doc.ClearSelection2 True
7797     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
7799     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
7800     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
7806     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7809     doc.ClearSelection2 True
7810     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7811     Set feature = InsertComponent("P01a", "block", transform, True)
7812     Remember "0", feature
7813     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7814     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7816     doc.ClearSelection2 True
7817     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7818     Set feature = InsertComponent("P02a", "ring", transform, False)
7819     Remember "1", feature
7820     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7823     doc.ClearSelection2 True
7824     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
7826     doc.ClearSelection2 True
7827     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7828     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
7829     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7830     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
7836     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7837     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7839     doc.ClearSelection2 True
7840     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7841     Set feature = InsertComponent("P01a", "block", transform, True)
7842     Remember "0", feature
7843     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7846     doc.ClearSelection2 True
7847     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7848     Set feature = InsertComponent("P02a", "ring", transform, False)
7849     Remember "1", feature
7850     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7853     doc.ClearSelection2 True
7854     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
7856     doc.ClearSelection2 True
7857     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7858     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
7859     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7860     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
7866     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7869     doc.ClearSelection2 True
7870     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7871     Set feature = InsertComponent("P01a", "block", transform, True)
7872     Remember "0", feature
7873     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7876     doc.ClearSelection2 True
7877     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7878     Set feature = InsertComponent("P02a", "ring", transform, False)
7879     Remember "1", feature
7880     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7883     doc.ClearSelection2 True
7884     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
7886     doc.ClearSelection2 True
7887     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7888     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
7889     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7890     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
7896     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7899     doc.ClearSelection2 True
7900     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7901     Set feature = InsertComponent("P01a", "block", transform, True)
7902     Remember "0", feature
7903     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7906     doc.ClearSelection2 True
7907     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7908     Set feature = InsertComponent("P02a", "ring", transform, False)
7909     Remember "1", feature
7910     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7913     doc.ClearSelection2 True
7914     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
7916     doc.ClearSelection2 True
7917     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7918     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
7919     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7920     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
7926     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7927     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7929     doc.ClearSelection2 True
7930     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7931     Set feature = InsertComponent("P01a", "block", transform, True)
7932     Remember "0", feature
7933     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7936     doc.ClearSelection2 True
7937     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7938     Set feature = InsertComponent("P02a", "ring", transform, False)
7939     Remember "1", feature
7940     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7943     doc.ClearSelection2 True
7944     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
7946     doc.ClearSelection2 True
7947     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
7948     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
7949     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
7950     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
7956     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7959     doc.ClearSelection2 True
7960     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7961     Set feature = InsertComponent("P01a", "block", transform, True)
7962     Remember "0", feature
7963     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7966     doc.ClearSelection2 True
7967     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7968     Set feature = InsertComponent("P02a", "ring", transform, False)
7969     Remember "1", feature
7970     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7973     doc.ClearSelection2 True
7974     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
7976     doc.ClearSelection2 True
7977     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
7978     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
7979     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
7980     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
7986     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7989     doc.ClearSelection2 True
7990     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7991     Set feature = InsertComponent("P03a", "P03a", transform, True)
7992     Remember "0", feature
7993     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7996     doc.ClearSelection2 True
7997     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7998     Set feature = InsertComponent("P16a", "P16a", transform, False)
7999     Remember "1", feature
8000     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8003     doc.ClearSelection2 True
8004     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8006     doc.ClearSelection2 True
8007     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8008     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8009     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8010     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8012     doc.ClearSelection2 True
8013     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8014     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8015     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8016     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
8022     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8023     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8025     doc.ClearSelection2 True
8026     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8027     Set feature = InsertComponent("P03a", "P03a", transform, True)
8028     Remember "0", feature
8029     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8030     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8032     doc.ClearSelection2 True
8033     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8034     Set feature = InsertComponent("P16a", "P16a", transform, False)
8035     Remember "1", feature
8036     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8039     doc.ClearSelection2 True
8040     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8042     doc.ClearSelection2 True
8043     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8044     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8045     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8046     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8048     doc.ClearSelection2 True
8049     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8050     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8051     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8052     Remember "2", feature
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
8064     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8065     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8067     doc.ClearSelection2 True
8068     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8069     Set feature = InsertComponent("P01a", "P01a", transform, True)
8070     Remember "0", feature
8071     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8074     doc.ClearSelection2 True
8075     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8076     Set feature = InsertComponent("P16a", "P16a", transform, False)
8077     Remember "1", feature
8078     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8081     doc.ClearSelection2 True
8082     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8083     tangentTry = 0
8084     tangentAlign = 1
8085     tangentLog = ""
8086     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8088         doc.ClearSelection2 True
8089         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8090         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8091         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8092         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
8093         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8094         If tangentOk Then Exit Do
8095         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
8096         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8098         doc.EditUndo2 1
8099         tangentAlign = 1 - tangentAlign
8100         tangentTry = tangentTry + 1
    Loop
8102     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8103     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8104     Remember "2", feature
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
8116     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8119     doc.ClearSelection2 True
8120     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8121     Set feature = InsertComponent("P01a", "P01a", transform, True)
8122     Remember "0", feature
8123     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8124     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8126     doc.ClearSelection2 True
8127     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8128     Set feature = InsertComponent("P16a", "P16a", transform, False)
8129     Remember "1", feature
8130     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8133     doc.ClearSelection2 True
8134     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8135     tangentTry = 0
8136     tangentAlign = 0
8137     tangentLog = ""
8138     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8140         doc.ClearSelection2 True
8141         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8142         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8143         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8144         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
8145         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8146         If tangentOk Then Exit Do
8147         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
8148         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8150         doc.EditUndo2 1
8151         tangentAlign = 1 - tangentAlign
8152         tangentTry = tangentTry + 1
    Loop
8154     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8155     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8156     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8165     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8166     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8168     doc.ClearSelection2 True
8169     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8170     Set feature = InsertComponent("P01a", "block", transform, True)
8171     Remember "0", feature
8172     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8175     doc.ClearSelection2 True
8176     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8177     Set feature = InsertComponent("P02a", "ring", transform, False)
8178     Remember "1", feature
8179     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8182     doc.ClearSelection2 True
8183     Set axis1 = WorldAxis(1, 0, 0)
8184     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8186     doc.ClearSelection2 True
8187     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8189     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8191     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8193     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8195     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8197     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8199     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8200     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8209     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8212     doc.ClearSelection2 True
8213     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8214     Set feature = InsertComponent("P01a", "block", transform, True)
8215     Remember "0", feature
8216     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8219     doc.ClearSelection2 True
8220     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8221     Set feature = InsertComponent("P02a", "ring", transform, False)
8222     Remember "1", feature
8223     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8224     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8226     doc.ClearSelection2 True
8227     Set axis1 = WorldAxis(1, 0, 0)
8228     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8230     doc.ClearSelection2 True
8231     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8233     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8235     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8237     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8239     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8241     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8243     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8244     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
8250     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8253     doc.ClearSelection2 True
8254     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8255     Set feature = InsertComponent("P01a", "block", transform, True)
8256     Remember "0", feature
8257     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8260     doc.ClearSelection2 True
8261     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8262     Set feature = InsertComponent("P02a", "ring", transform, False)
8263     Remember "1", feature
8264     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8267     doc.ClearSelection2 True
8268     AddConfigurationState "second", Array("ring"), "master"
8269     Set feature = lastFeature
8270     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
8276     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8277     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8279     doc.ClearSelection2 True
8280     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8281     Set feature = InsertComponent("P01a", "block", transform, True)
8282     Remember "0", feature
8283     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8286     doc.ClearSelection2 True
8287     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8288     Set feature = InsertComponent("P02a", "ring", transform, False)
8289     Remember "1", feature
8290     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8291     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8293     doc.ClearSelection2 True
8294     AddConfigurationState "second", Array("ring"), "second"
8295     Set feature = lastFeature
8296     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
8302     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8305     doc.ClearSelection2 True
8306     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8307     Set feature = InsertComponent("P01a", "block", transform, True)
8308     Remember "0", feature
8309     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8312     doc.ClearSelection2 True
8313     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8314     Set feature = InsertComponent("P02a", "ring", transform, False)
8315     Remember "1", feature
8316     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8319     doc.ClearSelection2 True
8320     AddDisplayStateState "View1", Array("ring"), "Default"
8321     Set feature = lastFeature
8322     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
8328     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8329     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8331     doc.ClearSelection2 True
8332     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8333     Set feature = InsertComponent("P01a", "block", transform, True)
8334     Remember "0", feature
8335     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8336     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8338     doc.ClearSelection2 True
8339     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8340     Set feature = InsertComponent("P02a", "ring", transform, False)
8341     Remember "1", feature
8342     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8345     doc.ClearSelection2 True
8346     AddDisplayStateState "View1", Array("ring"), "View1"
8347     Set feature = lastFeature
8348     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
8355     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8356     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8358     doc.ClearSelection2 True
8359     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8360     Set feature = InsertComponent("P01a", "block", transform, True)
8361     Remember "0", feature
8362     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8365     doc.ClearSelection2 True
8366     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8367     Set feature = InsertComponent("P02a", "ring", transform, False)
8368     Remember "1", feature
8369     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
8370     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8372     doc.ClearSelection2 True
8373     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8375     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8377     doc.GraphicsRedraw2
8378     Set feature = lastFeature
8379     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
8386     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8389     doc.ClearSelection2 True
8390     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8391     Set feature = InsertComponent("P01a", "block", transform, True)
8392     Remember "0", feature
8393     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8394     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8396     doc.ClearSelection2 True
8397     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8398     Set feature = InsertComponent("P02a", "ring", transform, False)
8399     Remember "1", feature
8400     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
8401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8403     doc.ClearSelection2 True
8404     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8406     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8408     doc.GraphicsRedraw2
8409     Set feature = lastFeature
8410     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8419     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
8420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8422     doc.ClearSelection2 True
8423     StartSketch "XZ", Nothing, 0.0#
8424     p = LocalPoint(0.0#, 0.0#, 0.0#)
8425     q = LocalPoint(0.04#, 0.0#, 0.0#)
8426     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8427     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8429     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8430     EndEntity
8431     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8433     segment.ConstructionGeometry = False
8434     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8435     p = LocalPoint(0.04#, 0.0#, 0.0#)
8436     q = LocalPoint(0.04#, 0.0#, 0.005#)
8437     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8438     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8440     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8441     EndEntity
8442     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8444     segment.ConstructionGeometry = False
8445     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8446     p = LocalPoint(0.04#, 0.0#, 0.005#)
8447     q = LocalPoint(0.005#, 0.0#, 0.005#)
8448     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8449     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8451     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8452     EndEntity
8453     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8455     segment.ConstructionGeometry = False
8456     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8457     p = LocalPoint(0.005#, 0.0#, 0.005#)
8458     q = LocalPoint(0.005#, 0.0#, 0.03#)
8459     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8460     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8462     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8463     EndEntity
8464     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8466     segment.ConstructionGeometry = False
8467     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8468     p = LocalPoint(0.005#, 0.0#, 0.03#)
8469     q = LocalPoint(0.0#, 0.0#, 0.03#)
8470     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8471     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8473     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8474     EndEntity
8475     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8477     segment.ConstructionGeometry = False
8478     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8479     p = LocalPoint(0.0#, 0.0#, 0.03#)
8480     q = LocalPoint(0.0#, 0.0#, 0.0#)
8481     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8482     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8484     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8485     EndEntity
8486     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8488     segment.ConstructionGeometry = False
8489     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8491     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8493     doc.SketchManager.InsertSketch True
8494     Set feature = NewestFeature()
8495     Remember "0", feature
8496     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8499     doc.ClearSelection2 True
8500     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8502     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8504     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8505     Remember "1", feature
8506     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8509     doc.ClearSelection2 True
8510     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
8511     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8513     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8514     Remember "2", feature
End Sub

Private Sub Build98()
    Dim feature As Object
8519     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
8520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8522     doc.ClearSelection2 True
8523     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
8524     Set feature = doc
8525     Remember "0", feature
End Sub
