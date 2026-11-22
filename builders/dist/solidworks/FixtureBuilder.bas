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
120     On Error GoTo Fatal
121     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
123     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
125     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
126     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
128     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
130     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
131     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
133     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
135     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
136     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
138     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
140     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
141     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
143     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
145     revision = app.RevisionNumber()
146     pieces = Split(revision, ".")
147     swMajor = CLng(pieces(0))
148     version = CStr(CLng(pieces(0)) + 1992)
149     build = "0"
150     If UBound(pieces) > 0 Then
151         build = pieces(1)
152         For i = 2 To UBound(pieces)
153             build = build & "-" & pieces(i)
        Next i
    End If
156     target = OUTPUT_FOLDER
157     Set fs = CreateObject("Scripting.FileSystemObject")
158     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
161         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
163         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
166     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
168     folder = fs.BuildPath(target, root)
169     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
171     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
172         attempt = attempt + 1
173         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
175         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
178     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
180     oldStep = app.GetUserPreferenceIntegerValue(78)
181     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
183     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
184     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
186     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
187     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
188     For i = 0 To 107 - 1
189         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
191     Set shellApp = CreateObject("WScript.Shell")
192     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
196     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
197     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
198     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
201     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
202     On Error Resume Next
203     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
204     Resume Cleanup
Cleanup:
206     On Error Resume Next
207     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
209     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
210     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
211     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
213     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
214     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
215     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
217     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
218     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
219     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
221     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
222     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
223     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
225     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
226     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
227     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
237     On Error GoTo Failed
238     Set doc = Nothing
239     Set loadedDocs = Nothing
240     started = Timer
241     identity = DesignId(index)
242     currentIdentity = identity
243     Set mitigations = CreateObject("Scripting.Dictionary")
244     Set primaryFailures = CreateObject("Scripting.Dictionary")
245     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
246     matrixLogged = False
247     drivenCount = 0
248     Set widthDimension = Nothing
249     apiInputs = "": callInputs = ""
250     stepLabel = identity & ": preflight"
251     status = "failed"
252     files = "[]"
253     currentFolder = folder
254     message = Unsupported(index)
255     If Len(message) = 0 Then message = MissingDependency(index, folder)
256     If Len(message) = 0 Then message = VersionGate(index, major)
257     If major < 26 Then message = "needs SolidWorks 2018+"
258     If Len(message) > 0 Then
259         status = "not_scripted"
260         GoTo Finished
    End If
262     Set refs = CreateObject("Scripting.Dictionary")
263     Set components = CreateObject("Scripting.Dictionary")
264     Set stateChecks = New Collection
265     Set loadedDocs = New Collection
266     Set lastFeature = Nothing
267     If IsDrawing(index) Then
268         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
270         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
272         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
273         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
274         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
276         loadedDocs.Add model.GetTitle()
    Else
278         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
281     Set doc = app.NewDocument(template, 0, 0#, 0#)
282     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
284     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
286     oldFeatureErrors = doc.ShowFeatureErrorDialog
287     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
289     doc.ShowFeatureErrorDialog = False
290     BuildDesign index
291     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
293         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
295     VerifyEquations
296     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
297     Set fs = CreateObject("Scripting.FileSystemObject")
298     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
299     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
300     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
302     SaveFile fs.BuildPath(folder, native)
303     If IsDrawing(index) Then
304         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
306         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
308         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
310         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
313     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
315         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
317         app.CloseDoc doc.GetTitle()
318         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
320         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
322     status = "ok"
323     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
324     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
327     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
328     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
329     status = "failed"
330     files = "[]"
331     Resume Finished
Finished:
333     On Error GoTo ReportFailed
334     priorRows = resultRows
335     If Len(priorRows) > 0 Then priorRows = priorRows & ","
336     GoSub PersistRow
337     On Error GoTo CleanupFailed
338     EndEntity
339     If status <> "ok" Then
340         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
342         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
344         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
346         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
348         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
350         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
352     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
354         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
356         app.CloseDoc doc.GetTitle()
    End If
358     Set doc = Nothing
359     If Not loadedDocs Is Nothing Then
360         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
362             app.CloseDoc CStr(title)
        Next title
    End If
365     Set loadedDocs = Nothing
366     On Error GoTo ReportFailed
367     GoSub PersistRow
368     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
369     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
372     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
373     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
374     status = "failed"
375     files = "[]"
376     GoSub PersistRow
377     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
380     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
382     elapsed = Timer - started
383     If elapsed < 0 Then elapsed = elapsed + 86400#
384     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
388     resultRows = priorRows & resultRow
389     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
390     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
396     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
397     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
402     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
404     TryTopologySelect = topology.Select4(appendSelection, data)
405     Exit Function
Failed:
407     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
412     If swMajor < 34 And Not always Then Exit Sub
413     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
414     mitigations(itemName) = mitigations(itemName) + 1
415     If primaryFailed Then
416         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
417         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
418         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
424     For Each itemName In mitigations.Keys
425         If Len(entries) > 0 Then entries = entries & " "
426         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
427         If primaryFailures.Exists(itemName) Then
428             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
431     If Len(entries) = 0 Then entries = "none"
432     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
437     For Each itemName In mitigations.Keys
438         If Len(entries) > 0 Then entries = entries & ","
439         counts = "{""count"":" & CStr(mitigations(itemName))
440         If primaryFailures.Exists(itemName) Then
441             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
443         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
445     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
450     channel = FreeFile
451     Open folder & "\FixtureBuilder.log" For Append As #channel
452     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
455     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
460     Set fs = CreateObject("Scripting.FileSystemObject")
461     If Len(tried) > 0 Then tried = tried & "; "
462     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
464     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
471     Set fs = CreateObject("Scripting.FileSystemObject")
472     Select Case kind
        Case "part"
474             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
476             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
478             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
480     If Len(override) > 0 Then
481         candidate = TryTemplate(override, tried)
482         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
485     defaultTemplate = app.GetUserPreferenceStringValue(preference)
486     If Len(defaultTemplate) > 0 Then
487         candidate = TryTemplate(defaultTemplate, tried)
488         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
491     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
493     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
495     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
497     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
499     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
501     extension = fs.GetExtensionName(filename)
502     For Each folder In Split(folders, ";")
503         folder = Trim$(CStr(folder))
504         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
506             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
507             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
509             match = fs.BuildPath(folder, "*." & extension)
510             If Len(tried) > 0 Then tried = tried & "; "
511             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
513             If fs.FolderExists(folder) Then
514                 match = Dir$(match)
515                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
517                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
518                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
519                     match = Dir$()
                Loop
            End If
        End If
    Next folder
524     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
528     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
534     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
535     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
541     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
543     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
545     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
547     Set manager = doc.Extension.CustomPropertyManager("")
548     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
550         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
552         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
555     configs = doc.GetConfigurationNames()
556     If Not IsEmpty(configs) Then
557         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
559             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
560             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
562                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
564                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
572     text = Replace(text, "\", "\\")
573     text = Replace(text, Chr$(34), "\" & Chr$(34))
574     text = Replace(text, vbCr, "\r")
575     text = Replace(text, vbLf, "\n")
576     text = Replace(text, vbTab, "\t")
577     For code = 0 To 31
578         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
580     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
585     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
586     Set regex = CreateObject("VBScript.RegExp")
587     regex.Global = True
588     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
589     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
594     Set stream = CreateObject("ADODB.Stream")
595     stream.Type = 2
596     stream.Charset = "utf-8"
597     stream.Open
598     stream.WriteText text
599     stream.Position = 0
600     stream.Type = 1
601     stream.Position = 3
602     Set binaryStream = CreateObject("ADODB.Stream")
603     binaryStream.Type = 1
604     binaryStream.Open
605     stream.CopyTo binaryStream
606     binaryStream.SaveToFile path, 2
607     binaryStream.Close
608     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
612     If itemName = "last" Then
613         Set Ref = lastFeature
    Else
615         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
620     Require feature, "Feature API returned no feature"
621     Set lastFeature = feature
622     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
624     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
628     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
632     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
638     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
640     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
642     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
645     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
647     If TypeOf entity Is SldWorks.SketchSegment Then
648         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
650         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
652         Set topology = entity
653         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
657             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
658             selected = TryTopologySelect(topology, appendSelection, data)
659             afterSelect = before
660             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
662                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
663                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
664                 If Select4Grew(appendSelection, before, afterSelect) Then
665                     RecordMitigation "select4-false-but-selected", True
666                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
667                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
672             selected = topology.Select4(appendSelection, data)
        End If
674         If Not selected Then
675             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
676             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
678             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
679                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
681             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
689     If appendSelection Then
690         Select4Grew = (after = before + 1)
    Else
692         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
701     If Not appendSelection Then Exit Function
702     RecordMitigation "multiselect2-append-count", True
703     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
704     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
705     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
706     If after <> before + 1 Then Exit Function
707     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
708     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
714     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
715     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
716     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
717     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
724     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
726     bodies = PartDocument(doc).GetBodies2(0, False)
727     If Not IsEmpty(bodies) Then
728         For Each body In bodies
729             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
731                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
734                 entities = body.GetEdges()
            End If
736             If Not IsEmpty(entities) Then
737                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
739                     closeFlag = entity.GetClosestPointOn(x, y, z)
740                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
741                     matches = False
742                     If distance <= 0.0000001 ^ 2 Then
743                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
745                             normal = entity.Normal
746                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
749                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
751                             tangent = curve.Evaluate2(closeFlag(3), 1)
752                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
753                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
756                     If matches Then
757                         count = count + 1
758                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
764     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
770     doc.ClearSelection2 True
771     If Not face Is Nothing Then
772         sketchPlane = "face"
773         Pick face, False, 0
    Else
775         sketchPlane = plane
776         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
778         Set feature = doc.FirstFeature()
779         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
781             If feature.GetTypeName2() = "RefPlane" Then
782                 If count = wanted Then Exit Do
783                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
786             Set feature = feature.GetNextFeature()
        Loop
788         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
790         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
791         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
793             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
794             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
796             doc.ClearSelection2 True
797             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
799             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
803     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
805     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
810     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
812     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
813     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
814     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
816     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
818     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
819     Require active, "Assembly activation failed"
820     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
822     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
823     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
825     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
826     Set components(itemName) = component
827     Ground component, grounded
828     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
833     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
835     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
836     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
838         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
841         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
847     Set assemblyDoc = doc
848     On Error GoTo Failed
849     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
851     Set doc = component.GetModelDoc2()
852     Require doc, "Component model is not loaded"
853     Set entity = Geom(kind, x, y, z, nx, ny, nz)
854     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
856     Set ComponentGeom = component.GetCorrespondingEntity(entity)
857     Require ComponentGeom, "Component entity mapping failed"
858     Exit Function
Failed:
860     message = "(line " & CStr(Erl) & "): " & Err.Description
861     Set doc = assemblyDoc
862     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
868     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
869     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
873         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
875         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
876         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
877         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
878         upper = 0#
879         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
881         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
882         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
885     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
886     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
896     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
898     bodies = PartDocument(doc).GetBodies2(0, False)
899     If Not IsEmpty(bodies) Then
900         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
902             entities = body.GetFaces()
903             If Not IsEmpty(entities) Then
904                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
906                     closeFlag = entity.GetClosestPointOn(x, y, z)
907                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
909                         Set surface = entity.GetSurface()
910                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
912                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
914                                 params = surface.CylinderParams
915                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
916                                 If length > 0 Then
917                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
918                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
919                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
920                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
921                                     If size > 0.000000001 Then
922                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
923                                             count = count + 1
924                                             Set CylinderFace = entity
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
935     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
940     Set assemblyDoc = doc
941     On Error GoTo Failed
942     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
944     Set doc = component.GetModelDoc2()
945     Require doc, "Component model is not loaded"
946     Set entity = CylinderFace(x, y, z, nx, ny, nz)
947     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
949     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
950     Require ComponentCylinderGeom, "Component entity mapping failed"
951     Exit Function
Failed:
953     message = "(line " & CStr(Erl) & "): " & Err.Description
954     Set doc = assemblyDoc
955     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
964     box = component.GetBox(False, False)
965     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
966     If nx <> 0 Then
967         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
969         index = 1: sign = ny: plane = py
    Else
971         index = 2: sign = nz: plane = pz
    End If
973     a = sign * (box(index) - plane)
974     b = sign * (box(index + 3) - plane)
975     low = a: high = b
976     If b < a Then
977         low = b: high = a
    End If
979     centre = (low + high) / 2
980     If wantOutside Then
981         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
983         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
985     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
992     Set surface = entity.GetSurface()
993     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
995     params = surface.CylinderParams
996     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
997     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1002     For Each item In values
1003         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1009     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1011     For Each key In components.Keys
1012         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1014         map(CStr(key)) = CStr(component.Name2)
    Next key
1016     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1027     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1028         RecordMitigation "showconfiguration-already-active", False, True
1029         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1032     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1034     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1035     If nowActive = configName Then
1036         If Not shown Then
1037             RecordMitigation "showconfiguration-false-but-active", True, True
1038             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1040         Exit Sub
    End If
1042     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1051     Set configManager = doc.ConfigurationManager
1052     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1054     existing = doc.GetConfigurationNames()
1055     If Not IsEmpty(existing) Then
1056         For Each item In existing
1057             If Len(names) > 0 Then names = names & ", "
1058             names = names & CStr(item)
1059             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1063     Set config = configManager.ActiveConfiguration
1064     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1066     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1069     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1070     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1072     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1074     If config.Name <> configName Then
1075         RecordMitigation "configuration-activate-after-add", True, True
1076         ActivateConfiguration doc, configName, "the new configuration"
1077         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1079     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1082         instance = CStr(components(CStr(item)).Name2)
1083         statuses = ""
1084         For attempt = 0 To 1
1085             If attempt = 1 Then
1086                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1088                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1091             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1093             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1094             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1095             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1097             status = component.SetSuppression2(0)
1098             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1099             If status = swSuppressionChangeOk Then
1100                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1101                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1102                 Exit For
            End If
        Next attempt
1105         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1107     wanted = master
1108     If requestedActive <> "master" Then wanted = configName
1109     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1111     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1113     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1114     Set entry = CreateObject("Scripting.Dictionary")
1115     entry("kind") = "configuration"
1116     entry("master") = master
1117     entry("name") = configName
1118     entry("active") = wanted
1119     entry("targets") = targets
1120     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1122     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1130     Set configManager = doc.ConfigurationManager
1131     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1133     Set config = configManager.ActiveConfiguration
1134     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1136     states = config.GetDisplayStates()
1137     If Not IsEmpty(states) Then
1138         For Each item In states
1139             If Len(names) > 0 Then names = names & ", "
1140             names = names & CStr(item)
1141             defaultState = CStr(item)
1142             count = count + 1
        Next item
    End If
1145     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1146     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1148     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1150     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1151     For Each item In targets
1152         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1154         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1156         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1158             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1160             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1162             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1163             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1166     wanted = defaultState
1167     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1169     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1170     Set entry = CreateObject("Scripting.Dictionary")
1171     entry("kind") = "display_state"
1172     entry("default") = defaultState
1173     entry("name") = stateName
1174     entry("active") = wanted
1175     entry("targets") = targets
1176     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1178     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1183     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1185     everyComponent = AssemblyDocument(model).GetComponents(True)
1186     If Not IsEmpty(everyComponent) Then
1187         For Each item In everyComponent
1188             Set component = item
    stepLabel = currentIdentity & ": Name2"
1190             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1193     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1201     existing = model.GetConfigurationNames()
1202     For Each item In existing
1203         If Len(names) > 0 Then names = names & ", "
1204         names = names & CStr(item)
1205         count = count + 1
1206         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1208     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1210     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1212     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1214     active = config.Name
1215     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1216     Set instanceMap = entry("components")
1217     For Each item In existing
1218         ActivateConfiguration model, CStr(item), "saved configuration"
1219         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1221         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1223             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1224             Set component = parts(CStr(instanceMap(label)))
1225             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1227             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1230     ActivateConfiguration model, active, "saved configuration (reactivating)"
1231     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1236     Set parts = SavedComponents(model)
1237     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1239     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1241         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1242         Set component = parts(CStr(instanceMap(label)))
1243         expected = swComponentVisible
1244         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1246         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1254     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1256     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1258     states = config.GetDisplayStates()
1259     For Each item In states
1260         If Len(names) > 0 Then names = names & ", "
1261         names = names & CStr(item)
1262         count = count + 1
1263         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1265     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1267     CheckVisibility model, entry, CStr(entry("active"))
1268     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1270         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1271         CheckVisibility model, entry, CStr(item)
    Next item
1273     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1280     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1281     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1282     Require model, "The saved assembly could not be reopened to read its states back"
1283     On Error GoTo Failed
1284     For Each entry In stateChecks
1285         If Len(report) > 0 Then report = report & "; "
1286         If CStr(entry("kind")) = "configuration" Then
1287             report = report & ReadBackConfiguration(model, entry)
        Else
1289             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1293     app.CloseDoc model.GetTitle()
1294     CheckSavedStates = "saved file read back: " & report
1295     Exit Function
Failed:
1297     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1299     app.CloseDoc model.GetTitle()
1300     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1305     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1307     Set feature = doc.FirstFeature()
1308     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1310         If feature.GetTypeName2() = "RefPlane" Then
1311             If count = wanted Then Exit Do
1312             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1315         Set feature = feature.GetNextFeature()
    Loop
1317     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1319     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1321     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1322     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1324         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1325         Require feature, "Reference plane failed"
1326         Set feature = NewestFeature()
    End If
1328     Require feature, "Reference plane failed"
1329     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1335     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1337     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1339     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1340     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1342     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1344     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1346     doc.ClearSelection2 True
1347     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1349     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1350     Set WorldAxis = NewestFeature()
1351     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1357     Set vertex = edge.GetStartVertex()
1358     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1360     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1362     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1363     For i = 0 To 1
1364         Set vertex = vertices(i)
1365         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1367         point = vertex.GetPoint()
1368         If PointDistance(point, startPoint) <= 0.0000001 Then
1369             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1371             radii(i) = endRadius
        Else
1373             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1376     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1377     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1381     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1387     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1388     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1390     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1395     ReDim result(LBound(values) To UBound(values))
1396     For i = LBound(values) To UBound(values)
1397         result(i) = CDbl(values(i))
    Next i
1399     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1404     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1406     Set point = app.GetMathUtility().CreatePoint(coordinates)
1407     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1409     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1411     Set point = point.MultiplyTransform(sketchTransform)
1412     Require point, "Math point transform failed"
1413     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1416         values = point.ArrayData
1417         RecordMitigation "arraydata-copy-always"
1418         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1419             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1421             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1425         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1436     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1437     matrix = TransformValues(sketchTransform)
1438     If Not MatrixUsable(matrix) Then Exit Function
1439     localValues = MatrixPoint(matrix, x, y, z)
1440     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1441     RecordMitigation "localpoint-arraydata-mismatch"
1442     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1445     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1454     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1455     If planar Then
1456         mapped = PlaneMap(x, y, z)
1457         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1458             RecoverLocalPoint = mapped
1459             Exit Function
        End If
    End If
1462     RecordMitigation "localpoint-zero-detected"
1463     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1464     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1465     If Not matrixLogged Then
1466         If IsArray(matrix) Then
1467             note = note & " matrix=" & NumberList(matrix)
        Else
1469             note = note & " matrix=unavailable"
        End If
1471         matrixLogged = True
    End If
1473     If MatrixUsable(matrix) Then
1474         localValues = MatrixPoint(matrix, x, y, z)
1475         If planar Then
1476             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1477                 RecordMitigation "localpoint-matrix-mismatch"
1478                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1479                 localValues = Empty
            End If
        End If
1482         If IsArray(localValues) Then
1483             RecordMitigation "localpoint-matrix"
1484             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1485             RecoverLocalPoint = localValues
1486             Exit Function
        End If
    End If
1489     If planar Then
1490         RecordMitigation "localpoint-planemap"
1491         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1492         RecoverLocalPoint = mapped
1493         Exit Function
    End If
1495     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1496     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1502     On Error GoTo Failed
1503     TransformValues = sketchTransform.ArrayData
1504     Exit Function
Failed:
1506     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1512     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1522     If Not IsArray(matrix) Then Exit Function
1523     first = LBound(matrix)
1524     If UBound(matrix) - first < 12 Then Exit Function
1525     For i = 0 To 12
1526         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1528     For i = 0 To 2
1529         For j = 0 To 2
1530             dot = 0#
1531             For k = 0 To 2
1532                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1534             expected = 0#
1535             If i = j Then expected = 1#
1536             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1539     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1545     first = LBound(matrix)
1546     scaleFactor = CDbl(matrix(first + 12))
1547     For j = 0 To 2
1548         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1550     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1555     For i = LBound(values) To UBound(values)
1556         If i > LBound(values) Then text = text & ","
1557         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1559     NumberList = text
End Function

Private Sub BeginEntity()
1563     If swMajor < 34 Then Exit Sub
1564     oldAddToDB = doc.SketchManager.AddToDB
1565     entityModeSaved = True
1566     doc.SketchManager.AddToDB = True
1567     RecordMitigation "addtodb-always"
1568     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1572     If Not entityModeSaved Then Exit Sub
1573     doc.SketchManager.AddToDB = oldAddToDB
1574     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1580     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1582     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1584     Set display = doc.AddDimension2(x, y, z)
1585     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1587     Set value = display.GetDimension2(0)
1588     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1590     value.SystemValue = size
1591     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
1598     Set equations = doc.GetEquationMgr()
1599     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
1601     index = equations.Add2(equations.GetCount(), text, True)
1602     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
1608     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
1610     text = """" & target.FullName & """ = " & rightSide
1611     AddEquation text
1612     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
1613     Set drivenDimensions(drivenCount) = target
1614     drivenExpected(drivenCount) = expected
1615     drivenLabels(drivenCount) = label & ": " & text
1616     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
1621     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
1623         measured = drivenDimensions(i).SystemValue
1624         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1632     Set feature = doc.FeatureByPositionReverse(0)
1633     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1635         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1637     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1643     Set feature = doc.FirstFeature()
1644     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1646         If feature.GetTypeName2() = wanted Then
1647             Set FindFeature = feature
1648             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1651         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1657     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1658     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1664     bodies = SolidBodies()
1665     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1667         properties = body.GetMassProperties(1#)
1668         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1670     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1677     direction(axisIndex) = side
1678     bodies = SolidBodies()
1679     first = True
1680     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1682         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1683         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1688         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1689         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1695     measured = MeasuredVolume()
1696     tolerance = 0.0001 * Abs(expected)
1697     If tolerance < 0.05 Then tolerance = 0.05
1698     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1699     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1704     measured = MeasuredExtreme(axisIndex, side)
1705     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1706     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1707     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1712     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1713     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1714     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1719     Set feature = FindFeature("SheetMetal")
1720     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1722     Set sheetData = feature.GetDefinition()
1723     Require sheetData, "Sheet-Metal feature data unavailable"
1724     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1729             Set allowance = sheetData.GetCustomBendAllowance()
1730             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1732             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1734             measured = allowance.KFactor
    End Select
1736     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1737     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1741     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1742     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
1748     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1750         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1751         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1753         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1755         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
1758     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1760     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
1761     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
1771     baseRoute = ""
1772     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
1773     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1774     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1776     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
1777     If Not feature Is Nothing Then
1778         baseRoute = "insert"
1779         Set BaseFlangeFeature = feature
1780         Exit Function
    End If
1782     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
1786     RecordMitigation "baseflange-doc-example", True, True
1787     PrepareBaseFlange profileFeature, kFactor, False
1788     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1790     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
1791     If Not feature Is Nothing Then
1792         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
1794         Set sheet = FindFeature("SheetMetal")
1795         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
1797         Set sheetData = sheet.GetDefinition()
1798         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1800         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
1802         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1804         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
1806         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1808         sheetData.ReleaseSelectionAccess
1809         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
1810         baseRoute = "insert"
1811         Set BaseFlangeFeature = feature
1812         Exit Function
    End If
1814     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
1816     RecordMitigation "baseflange-featuredata", True, True
1817     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1818     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1820     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
1821     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
1823     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
1825     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
1828     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
1830         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
1832         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
1835         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
1838     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
1840     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
1842     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1844     Set feature = doc.FeatureManager.CreateFeature(baseData)
1845     If Not feature Is Nothing Then
1846         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
1847         baseRoute = "featuredata"
1848         Set BaseFlangeFeature = feature
1849         Exit Function
    End If
1851     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
1852     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
1858     Set flange = FindFeature("SMBaseFlange")
1859     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
1861     Set baseFlangeData = flange.GetDefinition()
1862     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1864     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
1865     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
1867         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
1869         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
1872         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
1874         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
1877     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1879     baseFlangeData.ReleaseSelectionAccess
1880     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
1881     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
1886     near = MeasuredExtreme(axisIndex, -side)
1887     far = MeasuredExtreme(axisIndex, side)
1888     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
1889         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
1891         BaseFlangeSide = "wrong"
    Else
1893         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
1898     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
1903     doc.EditUndo2 1
1904     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
1913     Set profileFeature = lastFeature
1914     Require profileFeature, "Base flange profileFeature sketch missing"
1915     origin = planeOffset * 1000#
1916     depth = thickness * 1000#
    ' Step 0: the recipe's side.
1918     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
1919     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1920     If verdict = "other" Then BaseFlangeRefuse near, far, origin
1921     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
1923         RecordMitigation "baseflange-thicken-reverse", True, True
1924         BaseFlangeUndo
1925         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
1926         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1927         If verdict = "ok" Then
1928             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
1930             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
1933             RecordMitigation "baseflange-reverse-direction", True, True
1934             BaseFlangeUndo
1935             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
1936             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1937             If verdict = "ok" Then
1938                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
1940                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
1943                 RecordMitigation "baseflange-modify-reverse", True, True
1944                 BaseFlangeUndo
1945                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
1946                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1947                 For Each member In Array("ReverseThickness", "ReverseDirection")
1948                     If verdict = "ok" Then Exit For
1949                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
1950                     FlipBuiltBaseFlange CStr(member), tried
1951                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1952                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
1953                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
1954                         FlipBuiltBaseFlange CStr(member), tried
1955                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
1958                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
1959                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
1963     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
1964     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
1973     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
1975     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
1976     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
1978     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1980     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
1982     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1984     Set profileSketch = doc.SketchManager.ActiveSketch
1985     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1987     matrix = TransformValues(profileSketch.ModelToSketchTransform)
1988     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
1989     If IsArray(spanStart) Then
1990         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
1991         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
1992         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
1996         doc.ClearSelection2 True
1997         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
1999         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2001         segments = profileSketch.GetSketchSegments()
2002         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2003         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2005         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2007         Set endPoint = profileLine.GetEndPoint2()
2008         Require startPoint, "Converted flange edge has no start point"
2009         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2011         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2013         pb = Array(endPoint.X, endPoint.Y, 0#)
2014         count = 4
    End If
2016     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2017     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2018     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2019     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2020     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2021     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2022     For i = 0 To count - 2
2023         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2024         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2026         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2027         EndEntity
2028         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2031     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2033     doc.SketchManager.InsertSketch True
2034     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2038     Set flangeEdges(0) = edge
2039     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2040     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2048     ReDim edges(count - 1)
2049     ReDim sketches(count - 1)
2050     For i = 0 To count - 1
2051         Set edges(i) = flangeEdges(i)
2052         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2055     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2056     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2057     edgeList = edges
2058     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2060     result = flangeData.AddEdges(edgeList, sketchList)
2061     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2063     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2065     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2067     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2069     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2071     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2073     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2075     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2077     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2079     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2081     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2082     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2084         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2086         flangeData.UseReliefRatio = (reliefMode = 1)
2087         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2089             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2092             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2094             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2098     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2099     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2101     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2102     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2104     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2105     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2106         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2108     Set FlangeFeature = feature
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2118     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2120     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2122     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2123     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2125     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2127     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2128     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2132         RecordMitigation "corner-relief-body-scope", True, True
2133         bodyList = SolidBodies()
2134         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2135         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2137         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2139         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2140         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2141         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2142         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2144         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2145         If reliefError = swCornerReliefError_InvalidBody Then
2146             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2148             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2149             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2151             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2153         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2155     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2156     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2157     For index = LBound(corners) To UBound(corners)
2158         Set cornerItem = corners(index)
2159         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2161             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2163             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2165             cornerItem.SlotWidth = sizeValue
        End If
    Next index
2168     For index = 0 To UBound(corners) - LBound(corners)
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2170         reliefError = cornerData.GetCornerAtIndex(index, holder)
2171         If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2172         Set cornerItem = holder
2173         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": SlotLength"
2175             If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
        End If
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2179     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2180     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2181     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2191     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2193     b = edge.GetEndVertex().GetPoint()
2194     length = PointDistance(a, b)
2195     If kind = "width" Then
2196         If PointDistance(corner, b) < 0.000000001 Then
2197             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2199             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2201         startAt = firstValue: endAt = firstValue + secondValue
    Else
2203         k = 0
2204         For i = 1 To 2
2205             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2207         If b(k) < a(k) Then
2208             swap = a: a = b: b = swap
        End If
2210         startAt = firstValue: endAt = length - secondValue
    End If
2212     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2213     For i = 0 To 2
2214         unit(i) = (b(i) - a(i)) / length
2215         startPoint(i) = a(i) + unit(i) * startAt
2216         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2218     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2225     first = LBound(matrix)
2226     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2227     length = Sqr(du * du + dv * dv)
2228     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2229     nu = -dv / length: nv = du / length
2230     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2231     If component * side < 0 Then
2232         nu = -nu: nv = -nv: component = -component
    End If
2234     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2235     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long) As Object
    ' Point and lengths in metres. A hem folded away from the requested side is
    ' deleted once and rebuilt with Reverse; the side is measured, not assumed.
    Dim feature As Object, attempt As Long, reverseSide As Boolean, before As Double, grew As Boolean, after As Double, measuredText As String
2242     before = MeasuredExtreme(hemAxis, 1)
2243     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2245         doc.ClearSelection2 True
2246         Pick Geom("edge", x, y, z, dx, dy, dz), False, 0
2247         callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap))
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2249         Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2250         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
2251         after = MeasuredExtreme(hemAxis, 1)
2252         If Len(measuredText) > 0 Then measuredText = measuredText & ", "
2253         measuredText = measuredText & "Reverse=" & CStr(reverseSide) & ": " & Replace(Format$(after, "0.0000"), ",", ".") & " mm"
2254         grew = after > before + 0.001
2255         If grew = (hemSide > 0) Then Exit For
2256         If attempt = 1 Then Err.Raise 5, , "Hem folded away from the requested side with both Reverse values (" & callInputs & "); the " & Mid$("XYZ", hemAxis + 1, 1) & "+ extreme of the body was " & Replace(Format$(before, "0.0000"), ",", ".") & " mm before the hem and, after it, " & measuredText & " (a hem toward the requested side must " & IIf(hemSide > 0, "raise", "leave") & " it by more than 0.001 mm)"
2257         RecordMitigation "hem-reverse-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2259         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2261         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side hem selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2263         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the hem folded the wrong way"
2264         reverseSide = True
    Next attempt
2266     If reverseSide Then fallbackSuccesses("hem-reverse-retry") = fallbackSuccesses("hem-reverse-retry") + 1
    stepLabel = currentIdentity & ": GetTypeName2"
2268     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2269     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2274     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2275     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2276         RecordMitigation "hem-edge-at-flange-top", False, True
2277         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2282     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2292     matrix = view.ModelToViewTransform.ArrayData
2293     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2294     first = LBound(matrix)
2295     For i = 0 To 5
2296         ones = 0
2297         zeros = 0
2298         For j = 0 To 2
2299             If i < 3 Then
2300                 value = CDbl(matrix(first + 3 * i + j))
            Else
2302                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2304             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2305             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2307         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2309     For i = 0 To 2
2310         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2317     first = LBound(matrix)
2318     For j = 0 To 2
2319         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2321     For i = 0 To 2
2322         For j = 0 To 2
2323             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2326     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2330     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2338     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2343     For i = 0 To 2
2344         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2346     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2352     stored = record(key)
2353     If convert = 0 Then
2354         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2356         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2367     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2369     matrix = view.ModelToViewTransform.ArrayData
2370     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2372     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2373     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2374     Set found = New Collection
2375     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2377         Set curve = entity.GetCurve()
2378         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2380             If curve.IsLine() Then
2381                 Set record = CreateObject("Scripting.Dictionary")
2382                 record("kind") = "line"
2383                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2385                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2387                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2389                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2392                 parameters = curve.CircleParams
2393                 Set record = CreateObject("Scripting.Dictionary")
2394                 record("kind") = "circle"
2395                 Set record("entity") = entity
2396                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2398                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2403     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2404     chosen = -1
2405     For convert = 0 To 1
2406         ok = True
2407         For Each record In found
2408             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2409             If record("kind") = "line" Then
2410                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2413         If ok Then
2414             chosen = convert
2415             Exit For
        End If
    Next convert
2418     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2419     spaceName = IIf(chosen = 0, "model", "view")
2420     For Each record In found
2421         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2422         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2424     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2430     For Each record In records
2431         If record("kind") = "line" Then
2432             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2433                 Set PlanSingle = record
2434                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2443     For Each record In records
2444         If record("kind") = "circle" Then
2445             If NearFlat(record("a"), point) Then
2446                 Set PlanReference = record
2447                 Exit Function
            End If
        End If
    Next record
2451     For Each record In records
2452         If record("kind") = "line" Then
2453             a = record("a")
2454             b = record("b")
2455             runX = b(0) - a(0)
2456             runY = b(1) - a(1)
2457             size = Sqr(runX * runX + runY * runY)
2458             If size > 0.000000001 Then
2459                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2460                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2461                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2462                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2463                         Set PlanReference = record
2464                         Exit Function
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
2476     dx = second(0) - first(0)
2477     dy = second(1) - first(1)
2478     length = Sqr(dx * dx + dy * dy)
2479     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2480     Set lineRecord = PlanSingle(records, first, second)
2481     If Not lineRecord Is Nothing Then
2482         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2484         DimensionPlan.Add lineRecord
2485         Exit Function
    End If
2487     Set one = PlanReference(records, first, dx / length, dy / length)
2488     Set two = PlanReference(records, second, dx / length, dy / length)
2489     If one Is Nothing Or two Is Nothing Then Exit Function
2490     If one Is two Then Exit Function
2491     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2493     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2495     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2499     On Error GoTo Failed
2500     Pick entity, appendSelection, 0
2501     TryPick = True
2502     Exit Function
Failed:
2504     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2511     doc.ClearSelection2 True
2512     If source Is Nothing Then
2513         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2515         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2518         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2520         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2522         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2524     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2526     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2528     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2529         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2531         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2533         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2535         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2536         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2538     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2544     For Each record In plan
2545         If Len(kinds) > 0 Then kinds = kinds & "+"
2546         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2549     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2551     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2553     doc.ClearSelection2 True
2554     Set pickView = view
2555     i = 0
2556     For Each record In plan
2557         If Not TryPick(record("entity"), i > 0) Then
2558             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2560             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2561             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2563         i = i + 1
    Next record
2565     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2567     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
2569     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
2571     Set display = doc.AddDimension2(textX, textY, 0#)
2572     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
2574     Set dimensionValue = display.GetDimension2(0)
2575     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
2577     measured = dimensionValue.SystemValue / 0.001
2578     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2580     doc.ClearSelection2 True
2581     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2587     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
2589     Set view = drawingInterface.GetFirstView()
2590     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
2592         Set display = view.GetFirstDisplayDimension5()
2593         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
2595             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2596             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
2598             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
2600             If seen.Exists(key) Then
2601                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
2604                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
2607             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
2610         Set view = view.GetNextView()
    Loop
2612     For i = LBound(expected) To UBound(expected)
2613         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
2615         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2616         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
2618             seen.Remove key
        Else
2620             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
2624     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2625     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
2636     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
2638     Set sheetObject = drawingInterface.GetCurrentSheet()
2639     Require sheetObject, "The new drawing has no current sheet"
2640     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
2642     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
2643     labels = Array("base", "vertical", "beside")
2644     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
2645     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
2646     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
2647     For k = 0 To 2
2648         Set activeView = views(k)
2649         axes(k) = ViewDrop(activeView)
2650         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
2652         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
2654     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
2655     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
2656     ReDim expected(UBound(dims))
2657     For index = 0 To UBound(dims)
2658         dimensionItem = dims(index)
2659         expected(index) = CDbl(dimensionItem(0))
2660         chosenView = -1
2661         For k = 0 To 2
2662             If Not cacheDone(k) Then
2663                 Set activeView = views(k)
2664                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
2665                 cacheDone(k) = True
            End If
2667             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
2668             If Not plan Is Nothing Then
2669                 chosenView = k
2670                 Exit For
            End If
        Next k
2673         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
2674         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
2676         outline = activeView.GetOutline()
2677         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
2678         text = ""
    stepLabel = currentIdentity & ": Count"
2680         For k = 0 To plan.Count - 1
2681             If k > 0 Then text = text & " + "
2682             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
2685         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
2687     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2694     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2696     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2697     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2699     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2700     If Err.Number = 0 Then SaveFile path
2701     failureNumber = Err.Number
2702     failure = Err.Description
2703     failingStep = stepLabel
2704     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2706     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2707     stepLabel = failingStep
2708     On Error GoTo 0
2709     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2710     stepLabel = currentIdentity & ": DXF file check"
2711     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
2713     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
2715     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
2717     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
2722     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
2723     Set BreakCornerFeature = NewestFeature()
2724     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2726     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
2732     Set FoldedFlatPattern = FindFeature("FlatPattern")
2733     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
2735     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
2736     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
2737     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
2749     along = distance: across = distance * Tan(angle)
2750     If wantFlipped Then
2751         wanted = across: other = along
    Else
2753         wanted = along: other = across
    End If
2755     flipBit = wantFlipped
2756     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2758         doc.ClearSelection2 True
2759         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
2760         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2762         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
2763         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
2764         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
2766         closeFlag = face.GetClosestPointOn(ex, ey, ez)
2767         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
2768         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
2769         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
2770         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2772         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2774         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2776         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
2777         flipBit = Not flipBit
    Next attempt
2779     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
2780     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
2787     RecordMitigation "fillet3-variable-doc-example", True, True
2788     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2790     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
2792         doc.ClearSelection2 True
2793         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
2796     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
2797     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
2808     RecordMitigation "fillet-variable-featuredata", True, True
2809     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
2810     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
2811     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
2813     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2815     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
2816     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
2818     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
2819     Set edgeArray(0) = edge
2820     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
2822     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
2824     count = filletData.FilletItemsCount
2825     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
2827         RecordMitigation "fillet-variable-access-selections", True, True
2828         firstCount = count
2829         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
2830         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
2832         accessed = filletData.AccessSelections(doc, Nothing)
2833         failureNumber = Err.Number
2834         failure = Err.Description
2835         Err.Clear
2836         On Error GoTo 0
2837         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
2841             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
2842             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
2844         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
2846         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
2848         count = filletData.FilletItemsCount
2849         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2851             If accessed Then filletData.ReleaseSelectionAccess
2852             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
2854         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
2857     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
2859     Set ends(1) = edge.GetEndVertex()
2860     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
2862         Set filletItem = filletData.GetFilletItemAtIndex(index)
2863         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
2864         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
2866         point = filletItem.GetPoint()
2867         failure = Err.Description
2868         If Err.Number <> 0 Then point = Empty
2869         Err.Clear
2870         On Error GoTo 0
2871         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
2872         matched = -1
2873         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
2875             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
2877         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
2878         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
2879         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
2881         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2884     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2886     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
2887     If VariableFilletFeatureData Is Nothing Then
2888         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
2890         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
2895     If value Then
2896         YesNo = "True"
    Else
2898         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2907     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2909     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2911     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
2912     If selected Or after = before + 1 Then
2913         If Not selected Then
2914             RecordMitigation "feature-select2-false-but-selected", True, True
2915             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
2917         Exit Sub
    End If
2919     If Len(byNameType) > 0 Then
2920         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2922         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2924         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
2925             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
2926             Exit Sub
        End If
    End If
2929     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Sub SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
2935     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
2936     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2938         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2940         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2942         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
2943         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
2944         If grew = 1 Then
2945             If i > 0 Then
2946                 RecordMitigation "start-point-select-type", True, True
2947                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
2949             Exit Sub
        End If
    Next i
2952     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Sub

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
2958     If candidate Is Nothing Then
2959         Set made = NewestFeature()
    Else
2961         Set made = candidate
    End If
2963     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
2965     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
2967     shown = made.Name
2968     For Each piece In Split(LCase$(wanted), "|")
2969         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
2971     If shown = beforeName Or Not found Then
2972         stepLabel = currentIdentity & ": " & apiName
2973         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
2975     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
2980     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
2982     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
2986     If returned Then Exit Sub
2987     RecordMitigation "variable-helix-call-returned-false", False, True
2988     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
2996     Set helixData = helix.GetDefinition()
2997     If helixData Is Nothing Then
2998         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
2999         Exit Sub
    End If
3001     pitchCount = "n/a"
3002     If wantVariable Then
3003         pitchCount = "unreadable"
3004         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3006         pitchCount = CStr(helixData.PitchCount)
3007         If Err.Number <> 0 Then pitchCount = "unreadable"
3008         Err.Clear
3009         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3012     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3014     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3019     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3020     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3022         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3024     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3026         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3028     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3030         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3032     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3033     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3040     doc.ClearSelection2 True
3041     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3042     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3044     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3045     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3046     HelixReadBack made, expected, label, False
3047     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Defined by pitch and revolution; every later
    ' region's Height argument carries its cumulative revolutions.
    Dim beforeName As String, candidate As Object, made As Object, i As Long
    stepLabel = currentIdentity & ": ClearSelection2"
3055     doc.ClearSelection2 True
3056     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3057     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3059     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, swHelixDefinedBy_PitchAndRevolution, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3061     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3062     For i = 1 To (UBound(regions) + 1) \ 3 - 1
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3064         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(regions(3 * i), regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3067     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3068     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3069     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3070     Set BuildVariableHelix = made
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve (mark 0) and coincident with its start point (mark 1).
    Dim beforeName As String, made As Object, summary As String
    stepLabel = currentIdentity & ": ClearSelection2"
3077     doc.ClearSelection2 True
3078     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3079     SelectStartPoint x, y, z
3080     summary = SelectionSummary()
3081     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3083     Set made = doc.FeatureManager.InsertRefPlane(swRefPlaneReferenceConstraint_Perpendicular, 0#, swRefPlaneReferenceConstraint_Coincident, 0#, 0, 0#)
3084     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3085     Set PlaneNormalToCurve = made
End Function

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3091     doc.ClearSelection2 True
3092     sketchPlane = "on_plane"
3093     Require planeFeature, "Profile plane was not built"
3094     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3096     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3098     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3103     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3104     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3105     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3112     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3114     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3116     Set centrePoint = circleSegment.GetCenterPoint2()
3117     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3119     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3121     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3123     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3125     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3127     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3128     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3130     doc.SketchAddConstraints "sgATPIERCE"
3131     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3132     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3134     doc.ClearSelection2 True
3135     Exit Sub
Skipped:
3137     reason = Err.Description
3138     On Error Resume Next
3139     RecordMitigation "pierce-relation-skipped", True, True
3140     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3141     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3143     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3147     Select Case index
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
3259     Select Case index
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
3371     Select Case index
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
3383     Select Case index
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
3495     checkFailures = ""
3496     checkReport = ""
3497     Select Case index
        Case 0
3499             ExpectVolume 6000.0#
3500             ExpectBound 0, -1, -10.0#
3501             ExpectBound 1, -1, -15.0#
3502             ExpectBound 2, -1, 0.0#
3503             ExpectBound 0, 1, 10.0#
3504             ExpectBound 1, 1, 15.0#
3505             ExpectBound 2, 1, 10.0#
        Case 1
3507             ExpectVolume 7200.0#
3508             ExpectBound 0, -1, -10.0#
3509             ExpectBound 1, -1, -15.0#
3510             ExpectBound 2, -1, 0.0#
3511             ExpectBound 0, 1, 10.0#
3512             ExpectBound 1, 1, 15.0#
3513             ExpectBound 2, 1, 12.0#
        Case 2
3515             ExpectVolume 62831.85#
3516             ExpectBound 0, -1, -30.0#
3517             ExpectBound 1, -1, -30.0#
3518             ExpectBound 2, -1, 0.0#
3519             ExpectBound 0, 1, 30.0#
3520             ExpectBound 1, 1, 30.0#
3521             ExpectBound 2, 1, 40.0#
        Case 3
3523             ExpectVolume 47123.89#
3524             ExpectBound 2, -1, 0.0#
3525             ExpectBound 2, 1, 40.0#
        Case 4
3527             ExpectVolume 5803.65#
3528             ExpectBound 0, -1, -10.0#
3529             ExpectBound 1, -1, -15.0#
3530             ExpectBound 2, -1, 0.0#
3531             ExpectBound 0, 1, 10.0#
3532             ExpectBound 1, 1, 15.0#
3533             ExpectBound 2, 1, 10.0#
        Case 5
3535             ExpectVolume 5671.7#
3536             ExpectBound 0, -1, -10.0#
3537             ExpectBound 1, -1, -15.0#
3538             ExpectBound 2, -1, 0.0#
3539             ExpectBound 0, 1, 10.0#
3540             ExpectBound 1, 1, 15.0#
3541             ExpectBound 2, 1, 10.0#
        Case 6
3543             ExpectVolume 5991.42#
3544             ExpectBound 0, -1, -10.0#
3545             ExpectBound 1, -1, -15.0#
3546             ExpectBound 2, -1, 0.0#
3547             ExpectBound 0, 1, 10.0#
3548             ExpectBound 1, 1, 15.0#
3549             ExpectBound 2, 1, 10.0#
        Case 7
3551             ExpectVolume 5980.69#
3552             ExpectBound 0, -1, -10.0#
3553             ExpectBound 1, -1, -15.0#
3554             ExpectBound 2, -1, 0.0#
3555             ExpectBound 0, 1, 10.0#
3556             ExpectBound 1, 1, 15.0#
3557             ExpectBound 2, 1, 10.0#
        Case 8
3559             ExpectVolume 5982.83#
3560             ExpectBound 0, -1, -10.0#
3561             ExpectBound 1, -1, -15.0#
3562             ExpectBound 2, -1, 0.0#
3563             ExpectBound 0, 1, 10.0#
3564             ExpectBound 1, 1, 15.0#
3565             ExpectBound 2, 1, 10.0#
        Case 9
3567             ExpectBound 0, -1, -10.0#
3568             ExpectBound 1, -1, -15.0#
3569             ExpectBound 2, -1, 0.0#
3570             ExpectBound 0, 1, 10.0#
3571             ExpectBound 1, 1, 15.0#
3572             ExpectBound 2, 1, 10.0#
        Case 10
3574             ExpectBound 0, -1, -10.0#
3575             ExpectBound 1, -1, -15.0#
3576             ExpectBound 2, -1, 0.0#
3577             ExpectBound 0, 1, 10.0#
3578             ExpectBound 1, 1, 15.0#
3579             ExpectBound 2, 1, 10.0#
        Case 11
3581             ExpectVolume 5990.0#
3582             ExpectBound 0, -1, -10.0#
3583             ExpectBound 1, -1, -15.0#
3584             ExpectBound 2, -1, 0.0#
3585             ExpectBound 0, 1, 10.0#
3586             ExpectBound 1, 1, 15.0#
3587             ExpectBound 2, 1, 10.0#
        Case 12
3589             ExpectVolume 5977.5#
3590             ExpectBound 0, -1, -10.0#
3591             ExpectBound 1, -1, -15.0#
3592             ExpectBound 2, -1, 0.0#
3593             ExpectBound 0, 1, 10.0#
3594             ExpectBound 1, 1, 15.0#
3595             ExpectBound 2, 1, 10.0#
        Case 13
3597             ExpectVolume 5980.0#
3598             ExpectBound 0, -1, -10.0#
3599             ExpectBound 1, -1, -15.0#
3600             ExpectBound 2, -1, 0.0#
3601             ExpectBound 0, 1, 10.0#
3602             ExpectBound 1, 1, 15.0#
3603             ExpectBound 2, 1, 10.0#
        Case 14
3605             ExpectVolume 5980.0#
3606             ExpectBound 0, -1, -10.0#
3607             ExpectBound 1, -1, -15.0#
3608             ExpectBound 2, -1, 0.0#
3609             ExpectBound 0, 1, 10.0#
3610             ExpectBound 1, 1, 15.0#
3611             ExpectBound 2, 1, 10.0#
        Case 15
3613             ExpectVolume 5976.91#
3614             ExpectBound 0, -1, -10.0#
3615             ExpectBound 1, -1, -15.0#
3616             ExpectBound 2, -1, 0.0#
3617             ExpectBound 0, 1, 10.0#
3618             ExpectBound 1, 1, 15.0#
3619             ExpectBound 2, 1, 10.0#
        Case 16
3621             ExpectVolume 5976.91#
3622             ExpectBound 0, -1, -10.0#
3623             ExpectBound 1, -1, -15.0#
3624             ExpectBound 2, -1, 0.0#
3625             ExpectBound 0, 1, 10.0#
3626             ExpectBound 1, 1, 15.0#
3627             ExpectBound 2, 1, 10.0#
        Case 17
3629             ExpectVolume 2098.5#
3630             ExpectBound 0, -1, -10.0#
3631             ExpectBound 1, -1, -15.0#
3632             ExpectBound 2, -1, 0.0#
3633             ExpectBound 0, 1, 10.0#
3634             ExpectBound 1, 1, 15.0#
3635             ExpectBound 2, 1, 10.0#
        Case 18
3637             ExpectVolume 2672.0#
3638             ExpectBound 0, -1, -10.0#
3639             ExpectBound 1, -1, -15.0#
3640             ExpectBound 2, -1, 0.0#
3641             ExpectBound 0, 1, 10.0#
3642             ExpectBound 1, 1, 15.0#
3643             ExpectBound 2, 1, 10.0#
        Case 19
3645             ExpectVolume 11623.01#
3646             ExpectBound 0, -1, 0.0#
3647             ExpectBound 1, -1, 0.0#
3648             ExpectBound 2, -1, 0.0#
3649             ExpectBound 0, 1, 60.0#
3650             ExpectBound 1, 1, 40.0#
3651             ExpectBound 2, 1, 5.0#
        Case 20
3653             ExpectVolume 11497.35#
3654             ExpectBound 0, -1, 0.0#
3655             ExpectBound 1, -1, 0.0#
3656             ExpectBound 2, -1, 0.0#
3657             ExpectBound 0, 1, 60.0#
3658             ExpectBound 1, 1, 40.0#
3659             ExpectBound 2, 1, 5.0#
        Case 21
3661             ExpectVolume 13288.94#
3662             ExpectBound 0, -1, -30.0#
3663             ExpectBound 1, -1, -30.0#
3664             ExpectBound 2, -1, 0.0#
3665             ExpectBound 0, 1, 30.0#
3666             ExpectBound 1, 1, 30.0#
3667             ExpectBound 2, 1, 5.0#
        Case 22
3669             ExpectVolume 13006.19#
3670             ExpectBound 0, -1, -30.0#
3671             ExpectBound 1, -1, -30.0#
3672             ExpectBound 2, -1, 0.0#
3673             ExpectBound 0, 1, 30.0#
3674             ExpectBound 1, 1, 30.0#
3675             ExpectBound 2, 1, 5.0#
        Case 23
3677             ExpectVolume 6250.0#
3678             ExpectBound 0, -1, -10.0#
3679             ExpectBound 1, -1, -20.0#
3680             ExpectBound 2, -1, 0.0#
3681             ExpectBound 0, 1, 10.0#
3682             ExpectBound 1, 1, 20.0#
3683             ExpectBound 2, 1, 10.0#
        Case 24
3685             ExpectVolume 6300.0#
3686             ExpectBound 0, -1, -10.0#
3687             ExpectBound 1, -1, -20.0#
3688             ExpectBound 2, -1, 0.0#
3689             ExpectBound 0, 1, 10.0#
3690             ExpectBound 1, 1, 20.0#
3691             ExpectBound 2, 1, 10.0#
        Case 25
3693             ExpectVolume 825.71#
        Case 26
3695             ExpectVolume 1290.17#
        Case 27
3697             ExpectBound 0, -1, -10.0#
3698             ExpectBound 1, -1, -10.0#
3699             ExpectBound 2, -1, 0.0#
3700             ExpectBound 0, 1, 10.0#
3701             ExpectBound 1, 1, 10.0#
3702             ExpectBound 2, 1, 30.0#
        Case 28
3704             ExpectBound 0, -1, -10.0#
3705             ExpectBound 1, -1, -10.0#
3706             ExpectBound 2, -1, 0.0#
3707             ExpectBound 0, 1, 10.0#
3708             ExpectBound 1, 1, 10.0#
3709             ExpectBound 2, 1, 40.0#
        Case 29
3711             ExpectVolume 6000.0#
3712             ExpectSize 0, 20.0#
3713             ExpectSize 1, 30.0#
3714             ExpectSize 2, 10.0#
        Case 30
3716             ExpectVolume 9375.0#
3717             ExpectSize 0, 25.0#
3718             ExpectSize 1, 30.0#
3719             ExpectSize 2, 12.5#
        Case 31
3721             ExpectVolume 392.7#
3722             ExpectBound 0, -1, -5.0#
3723             ExpectBound 1, -1, -5.0#
3724             ExpectBound 2, -1, 15.0#
3725             ExpectBound 0, 1, 5.0#
3726             ExpectBound 1, 1, 5.0#
3727             ExpectBound 2, 1, 20.0#
        Case 32
3729             ExpectVolume 392.7#
3730             ExpectBound 0, -1, -5.0#
3731             ExpectBound 1, -1, -5.0#
3732             ExpectBound 2, -1, 20.0#
3733             ExpectBound 0, 1, 5.0#
3734             ExpectBound 1, 1, 5.0#
3735             ExpectBound 2, 1, 25.0#
        Case 33
3737             ExpectVolume 299.43#
        Case 34
3739             ExpectVolume 318.09#
        Case 35
3741             ExpectVolume 6000.0#
3742             ExpectBound 0, -1, -10.0#
3743             ExpectBound 1, -1, -15.0#
3744             ExpectBound 2, -1, 0.0#
3745             ExpectBound 0, 1, 10.0#
3746             ExpectBound 1, 1, 15.0#
3747             ExpectBound 2, 1, 10.0#
        Case 36
3749             ExpectVolume 6000.0#
3750             ExpectBound 0, -1, -10.0#
3751             ExpectBound 1, -1, -15.0#
3752             ExpectBound 2, -1, 0.0#
3753             ExpectBound 0, 1, 10.0#
3754             ExpectBound 1, 1, 15.0#
3755             ExpectBound 2, 1, 10.0#
        Case 37
3757             ExpectVolume 392.7#
3758             ExpectSize 0, 5.0#
3759             ExpectSize 1, 5.0#
3760             ExpectSize 2, 20.0#
        Case 38
3762             ExpectVolume 12000.0#
3763             ExpectBound 0, -1, 0.0#
3764             ExpectBound 1, -1, 0.0#
3765             ExpectBound 2, -1, 0.0#
3766             ExpectBound 0, 1, 100.0#
3767             ExpectBound 1, 1, 60.0#
3768             ExpectBound 2, 1, 2.0#
3769             ExpectSheet "bend_radius", 1.0#
3770             ExpectSheet "k_factor", 0.44#
3771             ExpectSheet "thickness", 2.0#
        Case 39
3773             ExpectVolume 15000.0#
3774             ExpectBound 0, -1, 0.0#
3775             ExpectBound 1, -1, 0.0#
3776             ExpectBound 2, -1, 0.0#
3777             ExpectBound 0, 1, 100.0#
3778             ExpectBound 1, 1, 60.0#
3779             ExpectBound 2, 1, 2.5#
3780             ExpectSheet "bend_radius", 1.0#
3781             ExpectSheet "k_factor", 0.44#
3782             ExpectSheet "thickness", 2.5#
        Case 40
3784             ExpectVolume 15428.32#
3785             ExpectBound 0, -1, 0.0#
3786             ExpectBound 1, -1, 0.0#
3787             ExpectBound 2, -1, 0.0#
3788             ExpectBound 0, 1, 100.0#
3789             ExpectBound 2, 1, 20.0#
3790             ExpectSheet "bend_radius", 1.0#
3791             ExpectSheet "k_factor", 0.44#
3792             ExpectSheet "thickness", 2.0#
        Case 41
3794             ExpectVolume 16428.32#
3795             ExpectBound 0, -1, 0.0#
3796             ExpectBound 1, -1, 0.0#
3797             ExpectBound 2, -1, 0.0#
3798             ExpectBound 0, 1, 100.0#
3799             ExpectBound 2, 1, 25.0#
3800             ExpectSheet "bend_radius", 1.0#
3801             ExpectSheet "k_factor", 0.44#
3802             ExpectSheet "thickness", 2.0#
        Case 42
3804             ExpectSheet "bend_radius", 1.0#
3805             ExpectSheet "k_factor", 0.44#
3806             ExpectSheet "thickness", 2.0#
        Case 43
3808             ExpectSheet "bend_radius", 1.0#
3809             ExpectSheet "k_factor", 0.44#
3810             ExpectSheet "thickness", 2.0#
        Case 44
3812             ExpectSheet "bend_radius", 1.0#
3813             ExpectSheet "k_factor", 0.44#
3814             ExpectSheet "thickness", 2.0#
        Case 45
3816             ExpectBound 0, -1, 0.0#
3817             ExpectBound 1, -1, 0.0#
3818             ExpectBound 2, -1, 0.0#
3819             ExpectBound 0, 1, 100.0#
3820             ExpectBound 2, 1, 20.0#
3821             ExpectSheet "bend_radius", 1.0#
3822             ExpectSheet "k_factor", 0.44#
3823             ExpectSheet "thickness", 2.0#
        Case 46
3825             ExpectBound 0, -1, 0.0#
3826             ExpectBound 1, -1, 0.0#
3827             ExpectBound 2, -1, 0.0#
3828             ExpectBound 0, 1, 100.0#
3829             ExpectBound 2, 1, 20.0#
3830             ExpectSheet "bend_radius", 1.0#
3831             ExpectSheet "k_factor", 0.44#
3832             ExpectSheet "thickness", 2.0#
        Case 47
3834             ExpectVolume 15428.32#
3835             ExpectBound 0, -1, 0.0#
3836             ExpectBound 1, -1, 0.0#
3837             ExpectBound 2, -1, 0.0#
3838             ExpectBound 0, 1, 100.0#
3839             ExpectBound 2, 1, 20.0#
3840             ExpectSheet "bend_radius", 1.0#
3841             ExpectSheet "k_factor", 0.44#
3842             ExpectSheet "thickness", 2.0#
        Case 49
3844             ExpectBound 0, -1, 0.0#
3845             ExpectBound 1, -1, 0.0#
3846             ExpectBound 2, -1, 0.0#
3847             ExpectBound 2, 1, 20.0#
3848             ExpectSheet "bend_radius", 1.0#
3849             ExpectSheet "k_factor", 0.44#
3850             ExpectSheet "thickness", 2.0#
        Case 50
3852             ExpectBound 0, -1, 0.0#
3853             ExpectBound 1, -1, 0.0#
3854             ExpectBound 2, -1, 0.0#
3855             ExpectBound 2, 1, 20.0#
3856             ExpectSheet "bend_radius", 1.0#
3857             ExpectSheet "k_factor", 0.44#
3858             ExpectSheet "thickness", 2.0#
        Case 51
3860             ExpectBound 0, -1, 0.0#
3861             ExpectBound 1, -1, 0.0#
3862             ExpectBound 2, -1, 0.0#
3863             ExpectBound 2, 1, 20.0#
3864             ExpectSheet "bend_radius", 1.0#
3865             ExpectSheet "k_factor", 0.44#
3866             ExpectSheet "thickness", 2.0#
        Case 52
3868             ExpectBound 0, -1, 0.0#
3869             ExpectBound 1, -1, 0.0#
3870             ExpectBound 2, -1, 0.0#
3871             ExpectBound 2, 1, 20.0#
3872             ExpectSheet "bend_radius", 1.0#
3873             ExpectSheet "k_factor", 0.44#
3874             ExpectSheet "thickness", 2.0#
        Case 53
3876             ExpectBound 0, -1, 0.0#
3877             ExpectBound 1, -1, 0.0#
3878             ExpectBound 2, -1, 0.0#
3879             ExpectBound 2, 1, 20.0#
3880             ExpectSheet "bend_radius", 1.0#
3881             ExpectSheet "k_factor", 0.44#
3882             ExpectSheet "thickness", 2.0#
        Case 54
3884             ExpectBound 0, -1, 0.0#
3885             ExpectBound 1, -1, 0.0#
3886             ExpectBound 2, -1, 0.0#
3887             ExpectBound 2, 1, 20.0#
3888             ExpectSheet "bend_radius", 1.0#
3889             ExpectSheet "k_factor", 0.44#
3890             ExpectSheet "thickness", 2.0#
        Case 55
3892             ExpectVolume 16970.8#
3893             ExpectSheet "bend_radius", 1.0#
3894             ExpectSheet "k_factor", 0.44#
3895             ExpectSheet "thickness", 2.0#
        Case 56
3897             ExpectVolume 17027.88#
3898             ExpectSheet "bend_radius", 1.0#
3899             ExpectSheet "k_factor", 0.44#
3900             ExpectSheet "thickness", 2.0#
        Case 60
3902             ExpectVolume 16970.8#
3903             ExpectSheet "bend_radius", 1.0#
3904             ExpectSheet "k_factor", 0.44#
3905             ExpectSheet "thickness", 2.0#
        Case 61
3907             ExpectSheet "bend_radius", 1.0#
3908             ExpectSheet "k_factor", 0.44#
3909             ExpectSheet "thickness", 2.0#
        Case 62
3911             ExpectBound 0, -1, 0.0#
3912             ExpectBound 1, -1, 0.0#
3913             ExpectBound 2, -1, 0.0#
3914             ExpectBound 2, 1, 20.0#
3915             ExpectSheet "bend_radius", 1.0#
3916             ExpectSheet "k_factor", 0.44#
3917             ExpectSheet "thickness", 2.0#
        Case 63
3919             ExpectVolume 15428.32#
3920             ExpectSheet "bend_radius", 1.0#
3921             ExpectSheet "k_factor", 0.44#
3922             ExpectSheet "thickness", 2.0#
        Case 64
3924             ExpectVolume 15428.32#
3925             ExpectSheet "bend_radius", 1.0#
3926             ExpectSheet "k_factor", 0.44#
3927             ExpectSheet "thickness", 2.0#
        Case 65
3929             ExpectVolume 15428.32#
3930             ExpectSheet "bend_radius", 1.0#
3931             ExpectSheet "k_factor", 0.44#
3932             ExpectSheet "thickness", 2.0#
        Case 66
3934             ExpectVolume 15428.32#
3935             ExpectSheet "bend_radius", 1.0#
3936             ExpectSheet "k_factor", 0.44#
3937             ExpectSheet "thickness", 2.0#
        Case 67
3939             ExpectVolume 11996.14#
3940             ExpectBound 0, -1, 0.0#
3941             ExpectBound 1, -1, 0.0#
3942             ExpectBound 2, -1, 0.0#
3943             ExpectBound 0, 1, 100.0#
3944             ExpectBound 1, 1, 60.0#
3945             ExpectBound 2, 1, 2.0#
3946             ExpectSheet "bend_radius", 1.0#
3947             ExpectSheet "k_factor", 0.44#
3948             ExpectSheet "thickness", 2.0#
        Case 68
3950             ExpectVolume 11989.27#
3951             ExpectBound 0, -1, 0.0#
3952             ExpectBound 1, -1, 0.0#
3953             ExpectBound 2, -1, 0.0#
3954             ExpectBound 0, 1, 100.0#
3955             ExpectBound 1, 1, 60.0#
3956             ExpectBound 2, 1, 2.0#
3957             ExpectSheet "bend_radius", 1.0#
3958             ExpectSheet "k_factor", 0.44#
3959             ExpectSheet "thickness", 2.0#
        Case 69
3961             ExpectVolume 11984.55#
3962             ExpectBound 0, -1, 0.0#
3963             ExpectBound 1, -1, 0.0#
3964             ExpectBound 2, -1, 0.0#
3965             ExpectBound 0, 1, 100.0#
3966             ExpectBound 1, 1, 60.0#
3967             ExpectBound 2, 1, 2.0#
3968             ExpectSheet "bend_radius", 1.0#
3969             ExpectSheet "k_factor", 0.44#
3970             ExpectSheet "thickness", 2.0#
        Case 70
3972             ExpectVolume 11943.45#
3973             ExpectBound 0, -1, 0.0#
3974             ExpectBound 1, -1, 0.0#
3975             ExpectBound 2, -1, 0.0#
3976             ExpectBound 0, 1, 100.0#
3977             ExpectBound 1, 1, 60.0#
3978             ExpectBound 2, 1, 2.0#
3979             ExpectSheet "bend_radius", 1.0#
3980             ExpectSheet "k_factor", 0.44#
3981             ExpectSheet "thickness", 2.0#
        Case 71
3983             ExpectVolume 11830.35#
3984             ExpectBound 0, -1, 0.0#
3985             ExpectBound 1, -1, 0.0#
3986             ExpectBound 2, -1, 0.0#
3987             ExpectBound 0, 1, 100.0#
3988             ExpectBound 1, 1, 60.0#
3989             ExpectBound 2, 1, 2.0#
3990             ExpectSheet "bend_radius", 1.0#
3991             ExpectSheet "k_factor", 0.44#
3992             ExpectSheet "thickness", 2.0#
        Case 72
3994             ExpectVolume 11660.71#
3995             ExpectBound 0, -1, 0.0#
3996             ExpectBound 1, -1, 0.0#
3997             ExpectBound 2, -1, 0.0#
3998             ExpectBound 0, 1, 100.0#
3999             ExpectBound 1, 1, 60.0#
4000             ExpectBound 2, 1, 2.0#
4001             ExpectSheet "bend_radius", 1.0#
4002             ExpectSheet "k_factor", 0.44#
4003             ExpectSheet "thickness", 2.0#
        Case 73
4005             ExpectVolume 11660.71#
4006             ExpectBound 0, -1, 0.0#
4007             ExpectBound 1, -1, 0.0#
4008             ExpectBound 2, -1, 0.0#
4009             ExpectBound 0, 1, 100.0#
4010             ExpectBound 1, 1, 60.0#
4011             ExpectBound 2, 1, 2.0#
4012             ExpectSheet "bend_radius", 1.0#
4013             ExpectSheet "k_factor", 0.44#
4014             ExpectSheet "thickness", 2.0#
        Case 97
4016             ExpectVolume 792.06#
4017             ExpectBound 0, -1, -11.0#
4018             ExpectBound 1, -1, -0.997#
4019             ExpectBound 2, -1, -11.0#
4020             ExpectBound 0, 1, 11.0#
4021             ExpectBound 1, 1, 20.997#
4022             ExpectBound 2, 1, 11.0#
        Case 98
4024             ExpectVolume 792.06#
4025             ExpectBound 0, -1, -11.0#
4026             ExpectBound 1, -1, -20.997#
4027             ExpectBound 2, -1, -11.0#
4028             ExpectBound 0, 1, 11.0#
4029             ExpectBound 1, 1, 0.997#
4030             ExpectBound 2, 1, 11.0#
        Case 99
4032             ExpectVolume 792.06#
4033             ExpectBound 0, -1, -11.0#
4034             ExpectBound 1, -1, -0.997#
4035             ExpectBound 2, -1, -11.0#
4036             ExpectBound 0, 1, 11.0#
4037             ExpectBound 1, 1, 20.997#
4038             ExpectBound 2, 1, 11.0#
        Case 100
4040             ExpectVolume 792.06#
4041             ExpectBound 0, -1, -11.0#
4042             ExpectBound 1, -1, -0.997#
4043             ExpectBound 2, -1, -11.0#
4044             ExpectBound 0, 1, 11.0#
4045             ExpectBound 1, 1, 20.997#
4046             ExpectBound 2, 1, 11.0#
        Case 101
4048             ExpectVolume 792.06#
4049             ExpectBound 0, -1, -11.0#
4050             ExpectBound 1, -1, -0.997#
4051             ExpectBound 2, -1, -11.0#
4052             ExpectBound 0, 1, 11.0#
4053             ExpectBound 1, 1, 20.997#
4054             ExpectBound 2, 1, 11.0#
        Case 102
4056             ExpectVolume 1580.51#
4057             ExpectBound 1, -1, -1.0#
4058             ExpectBound 1, 1, 1.0#
4059             ExpectSize 0, 59.512#
4060             ExpectSize 1, 2.0#
4061             ExpectSize 2, 57.023#
        Case 103
4063             ExpectBound 1, -1, -0.997#
4064             ExpectBound 1, 1, 20.998#
4065             ExpectSize 0, 28.612#
4066             ExpectSize 1, 21.995#
4067             ExpectSize 2, 28.173#
        Case 104
4069             ExpectBound 0, -1, -11.0#
4070             ExpectBound 1, -1, -0.997#
4071             ExpectBound 2, -1, -11.0#
4072             ExpectBound 0, 1, 11.0#
4073             ExpectBound 2, 1, 11.0#
        Case 105
4075             ExpectVolume 9608.63#
4076             ExpectBound 0, -1, 0.0#
4077             ExpectBound 1, -1, 0.0#
4078             ExpectBound 2, -1, 0.0#
4079             ExpectBound 0, 1, 40.0#
4080             ExpectBound 1, 1, 30.0#
4081             ExpectBound 2, 1, 30.0#
    End Select
4083     FinishChecks
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
4087     Select Case index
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
4199     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4203     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4209     Select Case index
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
4285             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4286             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4288             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4289             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4291             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4292             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4294             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4295             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4297             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4298             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4300             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4301             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4303             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4304             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4306             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4307             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4309             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4310             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4312             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4313             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4315             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4316             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4318             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4319             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4321             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4322             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4324             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4325             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4327             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4328             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4330             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4331             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4333             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4334             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4336             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4337             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4339             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4340             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4342             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4343             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4345             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4346             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4348             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4349             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4351             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4352             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
4363             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4372     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4375     doc.ClearSelection2 True
4376     StartSketch "XY", Nothing, 0.0#
4377     p = LocalPoint(0.0#, 0.0#, 0.0#)
4378     q = p
4379     p(0) = p(0) - 0.01#
4380     p(1) = p(1) - 0.015#
4381     q(0) = q(0) + 0.01#
4382     q(1) = q(1) + 0.015#
4383     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4384     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4386     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4387     EndEntity
4388     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4389     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4390     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4392     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4394     doc.SketchManager.InsertSketch True
4395     Set feature = NewestFeature()
4396     Remember "0", feature
4397     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4400     doc.ClearSelection2 True
4401     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4403     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4405     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4406     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4414     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4415     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4417     doc.ClearSelection2 True
4418     StartSketch "XY", Nothing, 0.0#
4419     p = LocalPoint(0.0#, 0.0#, 0.0#)
4420     q = p
4421     p(0) = p(0) - 0.01#
4422     p(1) = p(1) - 0.015#
4423     q(0) = q(0) + 0.01#
4424     q(1) = q(1) + 0.015#
4425     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4426     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4428     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4429     EndEntity
4430     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4431     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4432     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4434     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4436     doc.SketchManager.InsertSketch True
4437     Set feature = NewestFeature()
4438     Remember "0", feature
4439     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4440     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4442     doc.ClearSelection2 True
4443     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4445     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4447     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4448     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4457     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4458     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4460     doc.ClearSelection2 True
4461     StartSketch "XZ", Nothing, 0.0#
4462     p = LocalPoint(0.02#, 0.0#, 0.0#)
4463     q = LocalPoint(0.03#, 0.0#, 0.04#)
4464     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4465     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4467     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4468     EndEntity
4469     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4470     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4471     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4473     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4475     doc.SketchManager.InsertSketch True
4476     Set feature = NewestFeature()
4477     Remember "0", feature
4478     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4481     doc.ClearSelection2 True
4482     Set feature = Ref("last")
4483     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4485     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4487     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4489     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4491     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4492     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4501     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4502     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4504     doc.ClearSelection2 True
4505     StartSketch "XZ", Nothing, 0.0#
4506     p = LocalPoint(0.02#, 0.0#, 0.0#)
4507     q = LocalPoint(0.03#, 0.0#, 0.04#)
4508     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4509     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4511     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4512     EndEntity
4513     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4514     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4515     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4517     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4519     doc.SketchManager.InsertSketch True
4520     Set feature = NewestFeature()
4521     Remember "0", feature
4522     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4525     doc.ClearSelection2 True
4526     Set feature = Ref("last")
4527     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4529     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4531     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4533     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4535     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4536     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4545     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4548     doc.ClearSelection2 True
4549     StartSketch "XY", Nothing, 0.0#
4550     p = LocalPoint(0.0#, 0.0#, 0.0#)
4551     q = p
4552     p(0) = p(0) - 0.01#
4553     p(1) = p(1) - 0.015#
4554     q(0) = q(0) + 0.01#
4555     q(1) = q(1) + 0.015#
4556     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4557     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4559     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4560     EndEntity
4561     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4562     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4563     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4565     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4567     doc.SketchManager.InsertSketch True
4568     Set feature = NewestFeature()
4569     Remember "0", feature
4570     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4573     doc.ClearSelection2 True
4574     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4576     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4578     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4579     Remember "1", feature
4580     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4583     doc.ClearSelection2 True
4584     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4585     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4587     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4588     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4597     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4598     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4600     doc.ClearSelection2 True
4601     StartSketch "XY", Nothing, 0.0#
4602     p = LocalPoint(0.0#, 0.0#, 0.0#)
4603     q = p
4604     p(0) = p(0) - 0.01#
4605     p(1) = p(1) - 0.015#
4606     q(0) = q(0) + 0.01#
4607     q(1) = q(1) + 0.015#
4608     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4609     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4611     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4612     EndEntity
4613     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4614     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4615     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4617     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4619     doc.SketchManager.InsertSketch True
4620     Set feature = NewestFeature()
4621     Remember "0", feature
4622     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4623     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4625     doc.ClearSelection2 True
4626     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4628     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4630     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4631     Remember "1", feature
4632     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4633     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4635     doc.ClearSelection2 True
4636     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4637     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4639     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
4640     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4648     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4651     doc.ClearSelection2 True
4652     StartSketch "XY", Nothing, 0.0#
4653     p = LocalPoint(0.0#, 0.0#, 0.0#)
4654     q = p
4655     p(0) = p(0) - 0.01#
4656     p(1) = p(1) - 0.015#
4657     q(0) = q(0) + 0.01#
4658     q(1) = q(1) + 0.015#
4659     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4660     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4662     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4663     EndEntity
4664     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4665     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4666     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4668     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4670     doc.SketchManager.InsertSketch True
4671     Set feature = NewestFeature()
4672     Remember "0", feature
4673     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4676     doc.ClearSelection2 True
4677     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4679     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4681     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4682     Remember "1", feature
4683     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4684     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4686     doc.ClearSelection2 True
4687     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4689     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4690     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4691     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4699     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4702     doc.ClearSelection2 True
4703     StartSketch "XY", Nothing, 0.0#
4704     p = LocalPoint(0.0#, 0.0#, 0.0#)
4705     q = p
4706     p(0) = p(0) - 0.01#
4707     p(1) = p(1) - 0.015#
4708     q(0) = q(0) + 0.01#
4709     q(1) = q(1) + 0.015#
4710     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4711     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4713     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4714     EndEntity
4715     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4716     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4717     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4719     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4721     doc.SketchManager.InsertSketch True
4722     Set feature = NewestFeature()
4723     Remember "0", feature
4724     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4727     doc.ClearSelection2 True
4728     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4730     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4732     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4733     Remember "1", feature
4734     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
4735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4737     doc.ClearSelection2 True
4738     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4740     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4741     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4742     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4750     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4753     doc.ClearSelection2 True
4754     StartSketch "XY", Nothing, 0.0#
4755     p = LocalPoint(0.0#, 0.0#, 0.0#)
4756     q = p
4757     p(0) = p(0) - 0.01#
4758     p(1) = p(1) - 0.015#
4759     q(0) = q(0) + 0.01#
4760     q(1) = q(1) + 0.015#
4761     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4762     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4764     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4765     EndEntity
4766     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4767     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4768     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4770     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4772     doc.SketchManager.InsertSketch True
4773     Set feature = NewestFeature()
4774     Remember "0", feature
4775     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4776     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4778     doc.ClearSelection2 True
4779     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4781     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4783     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4784     Remember "1", feature
4785     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4788     doc.ClearSelection2 True
4789     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
4790     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4792     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4793     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4794     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
4804     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4807     doc.ClearSelection2 True
4808     StartSketch "XY", Nothing, 0.0#
4809     p = LocalPoint(0.0#, 0.0#, 0.0#)
4810     q = p
4811     p(0) = p(0) - 0.01#
4812     p(1) = p(1) - 0.015#
4813     q(0) = q(0) + 0.01#
4814     q(1) = q(1) + 0.015#
4815     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4816     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4818     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4819     EndEntity
4820     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4821     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4822     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4824     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4826     doc.SketchManager.InsertSketch True
4827     Set feature = NewestFeature()
4828     Remember "0", feature
4829     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4830     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4832     doc.ClearSelection2 True
4833     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4835     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4837     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4838     Remember "1", feature
4839     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
4840     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4842     doc.ClearSelection2 True
4843     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
4844     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
4845     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
4846     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4848     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
4849     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
4850     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
4851     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
4852     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
4862     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4865     doc.ClearSelection2 True
4866     StartSketch "XY", Nothing, 0.0#
4867     p = LocalPoint(0.0#, 0.0#, 0.0#)
4868     q = p
4869     p(0) = p(0) - 0.01#
4870     p(1) = p(1) - 0.015#
4871     q(0) = q(0) + 0.01#
4872     q(1) = q(1) + 0.015#
4873     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4874     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4876     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4877     EndEntity
4878     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4879     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4880     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4882     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4884     doc.SketchManager.InsertSketch True
4885     Set feature = NewestFeature()
4886     Remember "0", feature
4887     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4890     doc.ClearSelection2 True
4891     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4893     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4895     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4896     Remember "1", feature
4897     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
4898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4900     doc.ClearSelection2 True
4901     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
4902     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
4903     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
4904     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4906     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
4907     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
4908     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
4909     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
4910     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4918     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4921     doc.ClearSelection2 True
4922     StartSketch "XY", Nothing, 0.0#
4923     p = LocalPoint(0.0#, 0.0#, 0.0#)
4924     q = p
4925     p(0) = p(0) - 0.01#
4926     p(1) = p(1) - 0.015#
4927     q(0) = q(0) + 0.01#
4928     q(1) = q(1) + 0.015#
4929     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4930     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4932     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4933     EndEntity
4934     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4935     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4936     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4938     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4940     doc.SketchManager.InsertSketch True
4941     Set feature = NewestFeature()
4942     Remember "0", feature
4943     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4944     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4946     doc.ClearSelection2 True
4947     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4949     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4951     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4952     Remember "1", feature
4953     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
4954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4956     doc.ClearSelection2 True
4957     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4959     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
4960     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4961     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4969     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4972     doc.ClearSelection2 True
4973     StartSketch "XY", Nothing, 0.0#
4974     p = LocalPoint(0.0#, 0.0#, 0.0#)
4975     q = p
4976     p(0) = p(0) - 0.01#
4977     p(1) = p(1) - 0.015#
4978     q(0) = q(0) + 0.01#
4979     q(1) = q(1) + 0.015#
4980     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4981     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4983     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4984     EndEntity
4985     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4986     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4987     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4991     doc.SketchManager.InsertSketch True
4992     Set feature = NewestFeature()
4993     Remember "0", feature
4994     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4997     doc.ClearSelection2 True
4998     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5000     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5002     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5003     Remember "1", feature
5004     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5007     doc.ClearSelection2 True
5008     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5010     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5011     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5012     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5020     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5023     doc.ClearSelection2 True
5024     StartSketch "XY", Nothing, 0.0#
5025     p = LocalPoint(0.0#, 0.0#, 0.0#)
5026     q = p
5027     p(0) = p(0) - 0.01#
5028     p(1) = p(1) - 0.015#
5029     q(0) = q(0) + 0.01#
5030     q(1) = q(1) + 0.015#
5031     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5032     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5034     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5035     EndEntity
5036     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5037     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5038     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5040     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5042     doc.SketchManager.InsertSketch True
5043     Set feature = NewestFeature()
5044     Remember "0", feature
5045     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5048     doc.ClearSelection2 True
5049     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5051     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5053     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5054     Remember "1", feature
5055     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5058     doc.ClearSelection2 True
5059     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5060     If swMajor >= 34 Then
5061         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5063         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5066         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5068     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5069     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5077     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5080     doc.ClearSelection2 True
5081     StartSketch "XY", Nothing, 0.0#
5082     p = LocalPoint(0.0#, 0.0#, 0.0#)
5083     q = p
5084     p(0) = p(0) - 0.01#
5085     p(1) = p(1) - 0.015#
5086     q(0) = q(0) + 0.01#
5087     q(1) = q(1) + 0.015#
5088     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5089     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5091     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5092     EndEntity
5093     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5094     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5095     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5097     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5099     doc.SketchManager.InsertSketch True
5100     Set feature = NewestFeature()
5101     Remember "0", feature
5102     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5103     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5105     doc.ClearSelection2 True
5106     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5108     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5110     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5111     Remember "1", feature
5112     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5113     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5115     doc.ClearSelection2 True
5116     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5117     If swMajor >= 34 Then
5118         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5120         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5123         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5125     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5126     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5134     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5137     doc.ClearSelection2 True
5138     StartSketch "XY", Nothing, 0.0#
5139     p = LocalPoint(0.0#, 0.0#, 0.0#)
5140     q = p
5141     p(0) = p(0) - 0.01#
5142     p(1) = p(1) - 0.015#
5143     q(0) = q(0) + 0.01#
5144     q(1) = q(1) + 0.015#
5145     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5146     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5148     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5149     EndEntity
5150     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5151     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5152     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5154     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5156     doc.SketchManager.InsertSketch True
5157     Set feature = NewestFeature()
5158     Remember "0", feature
5159     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5160     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5162     doc.ClearSelection2 True
5163     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5165     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5167     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5168     Remember "1", feature
5169     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5172     doc.ClearSelection2 True
5173     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5174     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5175     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5183     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5184     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5186     doc.ClearSelection2 True
5187     StartSketch "XY", Nothing, 0.0#
5188     p = LocalPoint(0.0#, 0.0#, 0.0#)
5189     q = p
5190     p(0) = p(0) - 0.01#
5191     p(1) = p(1) - 0.015#
5192     q(0) = q(0) + 0.01#
5193     q(1) = q(1) + 0.015#
5194     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5195     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5197     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5198     EndEntity
5199     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5200     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5201     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5203     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5205     doc.SketchManager.InsertSketch True
5206     Set feature = NewestFeature()
5207     Remember "0", feature
5208     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5211     doc.ClearSelection2 True
5212     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5214     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5216     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5217     Remember "1", feature
5218     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5219     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5221     doc.ClearSelection2 True
5222     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5223     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5224     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5232     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5235     doc.ClearSelection2 True
5236     StartSketch "XY", Nothing, 0.0#
5237     p = LocalPoint(0.0#, 0.0#, 0.0#)
5238     q = p
5239     p(0) = p(0) - 0.01#
5240     p(1) = p(1) - 0.015#
5241     q(0) = q(0) + 0.01#
5242     q(1) = q(1) + 0.015#
5243     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5244     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5246     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5247     EndEntity
5248     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5249     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5250     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5252     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5254     doc.SketchManager.InsertSketch True
5255     Set feature = NewestFeature()
5256     Remember "0", feature
5257     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5260     doc.ClearSelection2 True
5261     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5263     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5265     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5266     Remember "1", feature
5267     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5270     doc.ClearSelection2 True
5271     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5273     doc.InsertFeatureShell 0.0015#, False
5274     Set feature = NewestFeature()
5275     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5277     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5278     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5286     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5289     doc.ClearSelection2 True
5290     StartSketch "XY", Nothing, 0.0#
5291     p = LocalPoint(0.0#, 0.0#, 0.0#)
5292     q = p
5293     p(0) = p(0) - 0.01#
5294     p(1) = p(1) - 0.015#
5295     q(0) = q(0) + 0.01#
5296     q(1) = q(1) + 0.015#
5297     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5298     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5300     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5301     EndEntity
5302     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5303     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5304     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5306     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5308     doc.SketchManager.InsertSketch True
5309     Set feature = NewestFeature()
5310     Remember "0", feature
5311     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5314     doc.ClearSelection2 True
5315     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5317     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5319     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5320     Remember "1", feature
5321     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5324     doc.ClearSelection2 True
5325     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5327     doc.InsertFeatureShell 0.002#, False
5328     Set feature = NewestFeature()
5329     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5331     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5332     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5343     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5344     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5346     doc.ClearSelection2 True
5347     StartSketch "XY", Nothing, 0.0#
5348     p = LocalPoint(0.0#, 0.0#, 0.0#)
5349     q = LocalPoint(0.06#, 0.04#, 0.0#)
5350     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5351     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5353     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5354     EndEntity
5355     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5356     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5357     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5359     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5361     doc.SketchManager.InsertSketch True
5362     Set feature = NewestFeature()
5363     Remember "0", feature
5364     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5365     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5367     doc.ClearSelection2 True
5368     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5370     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5372     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5373     Remember "1", feature
5374     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5377     doc.ClearSelection2 True
5378     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5379     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5381     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5382     Remember "hole", feature
5383     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5386     doc.ClearSelection2 True
5387     Set axis1 = WorldAxis(1, 0, 0)
5388     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5390     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5392     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5394     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5395     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5397     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5399     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5400     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5411     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5414     doc.ClearSelection2 True
5415     StartSketch "XY", Nothing, 0.0#
5416     p = LocalPoint(0.0#, 0.0#, 0.0#)
5417     q = LocalPoint(0.06#, 0.04#, 0.0#)
5418     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5419     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5421     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5422     EndEntity
5423     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5424     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5425     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5427     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5429     doc.SketchManager.InsertSketch True
5430     Set feature = NewestFeature()
5431     Remember "0", feature
5432     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5433     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5435     doc.ClearSelection2 True
5436     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5438     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5440     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5441     Remember "1", feature
5442     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5445     doc.ClearSelection2 True
5446     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5447     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5449     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5450     Remember "hole", feature
5451     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5454     doc.ClearSelection2 True
5455     Set axis1 = WorldAxis(1, 0, 0)
5456     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5458     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5460     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5462     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5463     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5465     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5467     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5468     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5477     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5478     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5480     doc.ClearSelection2 True
5481     StartSketch "XY", Nothing, 0.0#
5482     p = LocalPoint(0.0#, 0.0#, 0.0#)
5483     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5484     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5486     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5487     EndEntity
5488     Require segment, "Sketch entity creation failed"
5489     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5491     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5493     doc.SketchManager.InsertSketch True
5494     Set feature = NewestFeature()
5495     Remember "0", feature
5496     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5497     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5499     doc.ClearSelection2 True
5500     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5502     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5504     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5505     Remember "1", feature
5506     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5507     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5509     doc.ClearSelection2 True
5510     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5511     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5513     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5514     Remember "hole", feature
5515     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5518     doc.ClearSelection2 True
5519     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5521     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5523     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5524     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5526     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5528     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
5529     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5538     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5539     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5541     doc.ClearSelection2 True
5542     StartSketch "XY", Nothing, 0.0#
5543     p = LocalPoint(0.0#, 0.0#, 0.0#)
5544     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5545     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5547     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5548     EndEntity
5549     Require segment, "Sketch entity creation failed"
5550     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5552     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5554     doc.SketchManager.InsertSketch True
5555     Set feature = NewestFeature()
5556     Remember "0", feature
5557     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5558     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5560     doc.ClearSelection2 True
5561     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5563     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5565     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5566     Remember "1", feature
5567     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5568     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5570     doc.ClearSelection2 True
5571     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5572     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5574     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5575     Remember "hole", feature
5576     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5579     doc.ClearSelection2 True
5580     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5582     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5584     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5585     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5587     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5589     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
5590     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5598     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5601     doc.ClearSelection2 True
5602     StartSketch "XY", Nothing, 0.0#
5603     p = LocalPoint(0.0#, 0.0#, 0.0#)
5604     q = p
5605     p(0) = p(0) - 0.01#
5606     p(1) = p(1) - 0.015#
5607     q(0) = q(0) + 0.01#
5608     q(1) = q(1) + 0.015#
5609     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5610     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5612     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5613     EndEntity
5614     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5615     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5616     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5618     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5620     doc.SketchManager.InsertSketch True
5621     Set feature = NewestFeature()
5622     Remember "0", feature
5623     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5626     doc.ClearSelection2 True
5627     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5629     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5631     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5632     Remember "1", feature
5633     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5636     doc.ClearSelection2 True
5637     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5638     p = LocalPoint(0.0#, 0.015#, 0.005#)
5639     q = p
5640     p(0) = p(0) - 0.0025#
5641     p(1) = p(1) - 0.0025#
5642     q(0) = q(0) + 0.0025#
5643     q(1) = q(1) + 0.0025#
5644     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5645     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5647     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5648     EndEntity
5649     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5650     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5651     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5653     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5655     doc.SketchManager.InsertSketch True
5656     Set feature = NewestFeature()
5657     Remember "boss_profile", feature
5658     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5661     doc.ClearSelection2 True
5662     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5664     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5666     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5667     Remember "boss", feature
5668     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5671     doc.ClearSelection2 True
5672     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5674     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5676     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5677     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5679     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5681     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5682     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5690     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5693     doc.ClearSelection2 True
5694     StartSketch "XY", Nothing, 0.0#
5695     p = LocalPoint(0.0#, 0.0#, 0.0#)
5696     q = p
5697     p(0) = p(0) - 0.01#
5698     p(1) = p(1) - 0.015#
5699     q(0) = q(0) + 0.01#
5700     q(1) = q(1) + 0.015#
5701     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5702     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5704     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5705     EndEntity
5706     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5707     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5708     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5710     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5712     doc.SketchManager.InsertSketch True
5713     Set feature = NewestFeature()
5714     Remember "0", feature
5715     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5718     doc.ClearSelection2 True
5719     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5721     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5723     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5724     Remember "1", feature
5725     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5728     doc.ClearSelection2 True
5729     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5730     p = LocalPoint(0.0#, 0.015#, 0.005#)
5731     q = p
5732     p(0) = p(0) - 0.003#
5733     p(1) = p(1) - 0.0025#
5734     q(0) = q(0) + 0.003#
5735     q(1) = q(1) + 0.0025#
5736     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5737     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5739     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5740     EndEntity
5741     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5742     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5743     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5745     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5747     doc.SketchManager.InsertSketch True
5748     Set feature = NewestFeature()
5749     Remember "boss_profile", feature
5750     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5753     doc.ClearSelection2 True
5754     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5756     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5758     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5759     Remember "boss", feature
5760     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5763     doc.ClearSelection2 True
5764     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5766     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5768     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5769     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5771     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5773     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5774     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
5783     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
5784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5786     doc.ClearSelection2 True
5787     StartSketch "XY", Nothing, 0.0#
5788     p = LocalPoint(0.0#, 0.0#, 0.0#)
5789     q = LocalPoint(0.03#, 0.0#, 0.0#)
5790     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5791     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5793     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5794     EndEntity
5795     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5797     segment.ConstructionGeometry = False
5798     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5799     p = LocalPoint(0.03#, 0.0#, 0.0#)
5800     q = LocalPoint(0.04#, 0.01#, 0.0#)
5801     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
5802     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
5803     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
5805     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
5806     EndEntity
5807     Require segment, "Sketch entity creation failed"
5808     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
5809     p = LocalPoint(0.04#, 0.01#, 0.0#)
5810     q = LocalPoint(0.04#, 0.03#, 0.0#)
5811     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5812     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5814     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5815     EndEntity
5816     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5818     segment.ConstructionGeometry = False
5819     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5821     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5823     doc.SketchManager.InsertSketch True
5824     Set feature = NewestFeature()
5825     Remember "path", feature
5826     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5829     doc.ClearSelection2 True
5830     StartSketch "YZ", Nothing, 0.0#
5831     p = LocalPoint(0.0#, 0.0#, 0.0#)
5832     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
5833     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5835     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
5836     EndEntity
5837     Require segment, "Sketch entity creation failed"
5838     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5840     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5842     doc.SketchManager.InsertSketch True
5843     Set feature = NewestFeature()
5844     Remember "profile", feature
5845     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5848     doc.ClearSelection2 True
5849     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5851     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5852     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5854     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5856     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5857     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
5866     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
5867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5869     doc.ClearSelection2 True
5870     StartSketch "XY", Nothing, 0.0#
5871     p = LocalPoint(0.0#, 0.0#, 0.0#)
5872     q = LocalPoint(0.03#, 0.0#, 0.0#)
5873     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5874     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5876     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5877     EndEntity
5878     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5880     segment.ConstructionGeometry = False
5881     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5882     p = LocalPoint(0.03#, 0.0#, 0.0#)
5883     q = LocalPoint(0.04#, 0.01#, 0.0#)
5884     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
5885     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
5886     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
5888     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
5889     EndEntity
5890     Require segment, "Sketch entity creation failed"
5891     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
5892     p = LocalPoint(0.04#, 0.01#, 0.0#)
5893     q = LocalPoint(0.04#, 0.03#, 0.0#)
5894     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5895     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5897     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5898     EndEntity
5899     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5901     segment.ConstructionGeometry = False
5902     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5904     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5906     doc.SketchManager.InsertSketch True
5907     Set feature = NewestFeature()
5908     Remember "path", feature
5909     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5912     doc.ClearSelection2 True
5913     StartSketch "YZ", Nothing, 0.0#
5914     p = LocalPoint(0.0#, 0.0#, 0.0#)
5915     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
5916     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5918     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
5919     EndEntity
5920     Require segment, "Sketch entity creation failed"
5921     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5923     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5925     doc.SketchManager.InsertSketch True
5926     Set feature = NewestFeature()
5927     Remember "profile", feature
5928     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5929     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5931     doc.ClearSelection2 True
5932     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5934     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5935     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5937     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5939     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5940     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5949     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
5950     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5952     doc.ClearSelection2 True
5953     StartSketch "XY", Nothing, 0.0#
5954     p = LocalPoint(0.0#, 0.0#, 0.0#)
5955     q = p
5956     p(0) = p(0) - 0.01#
5957     p(1) = p(1) - 0.01#
5958     q(0) = q(0) + 0.01#
5959     q(1) = q(1) + 0.01#
5960     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5961     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5963     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5964     EndEntity
5965     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5966     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5967     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5969     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5971     doc.SketchManager.InsertSketch True
5972     Set feature = NewestFeature()
5973     Remember "bottom", feature
5974     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
5975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5977     doc.ClearSelection2 True
5978     StartSketch "XY", Nothing, 0.03#
5979     p = LocalPoint(0.0#, 0.0#, 0.03#)
5980     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5981     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5983     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5984     EndEntity
5985     Require segment, "Sketch entity creation failed"
5986     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5988     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5990     doc.SketchManager.InsertSketch True
5991     Set feature = NewestFeature()
5992     Remember "top", feature
5993     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
5994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5996     doc.ClearSelection2 True
5997     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5999     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6000     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6002     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6004     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6005     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6014     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6017     doc.ClearSelection2 True
6018     StartSketch "XY", Nothing, 0.0#
6019     p = LocalPoint(0.0#, 0.0#, 0.0#)
6020     q = p
6021     p(0) = p(0) - 0.01#
6022     p(1) = p(1) - 0.01#
6023     q(0) = q(0) + 0.01#
6024     q(1) = q(1) + 0.01#
6025     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6026     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6028     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6029     EndEntity
6030     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6031     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6032     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6034     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6036     doc.SketchManager.InsertSketch True
6037     Set feature = NewestFeature()
6038     Remember "bottom", feature
6039     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6042     doc.ClearSelection2 True
6043     StartSketch "XY", Nothing, 0.04#
6044     p = LocalPoint(0.0#, 0.0#, 0.04#)
6045     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6046     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6048     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6049     EndEntity
6050     Require segment, "Sketch entity creation failed"
6051     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6053     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6055     doc.SketchManager.InsertSketch True
6056     Set feature = NewestFeature()
6057     Remember "top", feature
6058     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6061     doc.ClearSelection2 True
6062     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6064     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6065     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6067     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6069     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6070     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6079     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6082     doc.ClearSelection2 True
6083     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6085     Set feature = doc.FirstFeature()
6086     Remember "0", feature
6087     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6090     doc.ClearSelection2 True
6091     StartSketch "XY", Nothing, 0.0#
6092     p = LocalPoint(0.0#, 0.0#, 0.0#)
6093     q = p
6094     p(0) = p(0) - 0.01#
6095     p(1) = p(1) - 0.015#
6096     q(0) = q(0) + 0.01#
6097     q(1) = q(1) + 0.015#
6098     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6099     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6101     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6102     EndEntity
6103     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6104     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6105     Set widthDimension = lastDimension
6106     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6108     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6110     doc.SketchManager.InsertSketch True
6111     Set feature = NewestFeature()
6112     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6113     Set widthDimension = Nothing
6114     Remember "1", feature
6115     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6118     doc.ClearSelection2 True
6119     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6121     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6123     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6124     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6126     Set display = feature.GetFirstDisplayDimension()
6127     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6129     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6130     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6139     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6140     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6142     doc.ClearSelection2 True
6143     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6145     Set feature = doc.FirstFeature()
6146     Remember "0", feature
6147     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6150     doc.ClearSelection2 True
6151     StartSketch "XY", Nothing, 0.0#
6152     p = LocalPoint(0.0#, 0.0#, 0.0#)
6153     q = p
6154     p(0) = p(0) - 0.0125#
6155     p(1) = p(1) - 0.015#
6156     q(0) = q(0) + 0.0125#
6157     q(1) = q(1) + 0.015#
6158     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6159     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6161     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6162     EndEntity
6163     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6164     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6165     Set widthDimension = lastDimension
6166     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6168     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6170     doc.SketchManager.InsertSketch True
6171     Set feature = NewestFeature()
6172     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6173     Set widthDimension = Nothing
6174     Remember "1", feature
6175     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6178     doc.ClearSelection2 True
6179     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6181     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6183     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6184     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6186     Set display = feature.GetFirstDisplayDimension()
6187     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6189     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6190     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6197     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6200     doc.ClearSelection2 True
6201     StartSketch "XY", Nothing, 0.015#
6202     p = LocalPoint(0.0#, 0.0#, 0.015#)
6203     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6204     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6206     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6207     EndEntity
6208     Require segment, "Sketch entity creation failed"
6209     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6211     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6213     doc.SketchManager.InsertSketch True
6214     Set feature = NewestFeature()
6215     Remember "0", feature
6216     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6219     doc.ClearSelection2 True
6220     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6222     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6224     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6225     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6232     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6235     doc.ClearSelection2 True
6236     StartSketch "XY", Nothing, 0.02#
6237     p = LocalPoint(0.0#, 0.0#, 0.02#)
6238     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6239     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6241     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6242     EndEntity
6243     Require segment, "Sketch entity creation failed"
6244     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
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
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6268     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6271     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6273     doc.SketchManager.Insert3DSketch True
6274     p = Array(0.0#, 0.0#, 0.0#)
6275     q = Array(0.02#, 0.0#, 0.0#)
6276     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6277     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6279     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6280     EndEntity
6281     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6283     segment.ConstructionGeometry = False
6284     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6285     p = Array(0.02#, 0.0#, 0.0#)
6286     q = Array(0.02#, 0.02#, 0.01#)
6287     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6288     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6290     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6291     EndEntity
6292     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6294     segment.ConstructionGeometry = False
6295     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6297     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6299     doc.SketchManager.Insert3DSketch True
6300     Set feature = NewestFeature()
6301     Remember "path", feature
6302     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6305     doc.ClearSelection2 True
6306     StartSketch "YZ", Nothing, 0.0#
6307     p = LocalPoint(0.0#, 0.0#, 0.0#)
6308     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6309     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6311     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6312     EndEntity
6313     Require segment, "Sketch entity creation failed"
6314     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6316     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6318     doc.SketchManager.InsertSketch True
6319     Set feature = NewestFeature()
6320     Remember "profile", feature
6321     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6324     doc.ClearSelection2 True
6325     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6327     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6328     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6330     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6332     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6333     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6341     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6344     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6346     doc.SketchManager.Insert3DSketch True
6347     p = Array(0.0#, 0.0#, 0.0#)
6348     q = Array(0.02#, 0.0#, 0.0#)
6349     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6350     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6352     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6353     EndEntity
6354     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6356     segment.ConstructionGeometry = False
6357     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6358     p = Array(0.02#, 0.0#, 0.0#)
6359     q = Array(0.02#, 0.02#, 0.015#)
6360     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6361     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6363     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6364     EndEntity
6365     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6367     segment.ConstructionGeometry = False
6368     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6370     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6372     doc.SketchManager.Insert3DSketch True
6373     Set feature = NewestFeature()
6374     Remember "path", feature
6375     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6378     doc.ClearSelection2 True
6379     StartSketch "YZ", Nothing, 0.0#
6380     p = LocalPoint(0.0#, 0.0#, 0.0#)
6381     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6382     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6384     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6385     EndEntity
6386     Require segment, "Sketch entity creation failed"
6387     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6389     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6391     doc.SketchManager.InsertSketch True
6392     Set feature = NewestFeature()
6393     Remember "profile", feature
6394     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6397     doc.ClearSelection2 True
6398     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6400     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6401     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6403     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6405     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6406     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6415     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6418     doc.ClearSelection2 True
6419     StartSketch "XY", Nothing, 0.0#
6420     p = LocalPoint(0.0#, 0.0#, 0.0#)
6421     q = p
6422     p(0) = p(0) - 0.01#
6423     p(1) = p(1) - 0.015#
6424     q(0) = q(0) + 0.01#
6425     q(1) = q(1) + 0.015#
6426     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6427     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6429     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6430     EndEntity
6431     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6432     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6433     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6435     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6437     doc.SketchManager.InsertSketch True
6438     Set feature = NewestFeature()
6439     Remember "0", feature
6440     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6443     doc.ClearSelection2 True
6444     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6446     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6448     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6449     Remember "1", feature
6450     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6453     doc.ClearSelection2 True
6454     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6456     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6458     doc.GraphicsRedraw2
6459     Set feature = lastFeature
6460     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6469     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6472     doc.ClearSelection2 True
6473     StartSketch "XY", Nothing, 0.0#
6474     p = LocalPoint(0.0#, 0.0#, 0.0#)
6475     q = p
6476     p(0) = p(0) - 0.01#
6477     p(1) = p(1) - 0.015#
6478     q(0) = q(0) + 0.01#
6479     q(1) = q(1) + 0.015#
6480     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6481     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6483     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6484     EndEntity
6485     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6486     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6487     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6489     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6491     doc.SketchManager.InsertSketch True
6492     Set feature = NewestFeature()
6493     Remember "0", feature
6494     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6497     doc.ClearSelection2 True
6498     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6500     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6502     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6503     Remember "1", feature
6504     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6505     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6507     doc.ClearSelection2 True
6508     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6510     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6512     doc.GraphicsRedraw2
6513     Set feature = lastFeature
6514     Remember "2", feature
6515     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
6516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6518     doc.ClearSelection2 True
6519     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6521     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6523     doc.GraphicsRedraw2
6524     Set feature = lastFeature
6525     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6532     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6535     doc.ClearSelection2 True
6536     StartSketch "XY", Nothing, 0.0#
6537     p = LocalPoint(0.0#, 0.0#, 0.0#)
6538     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6539     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6541     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6542     EndEntity
6543     Require segment, "Sketch entity creation failed"
6544     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6546     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6548     doc.SketchManager.InsertSketch True
6549     Set feature = NewestFeature()
6550     Remember "0", feature
6551     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6554     doc.ClearSelection2 True
6555     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6557     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6559     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6560     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6568     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6571     doc.ClearSelection2 True
6572     StartSketch "XY", Nothing, 0.0#
6573     p = LocalPoint(0.0#, 0.0#, 0.0#)
6574     q = LocalPoint(0.1#, 0.06#, 0.0#)
6575     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6576     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6578     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6579     EndEntity
6580     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6581     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6582     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6584     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6586     doc.SketchManager.InsertSketch True
6587     Set feature = NewestFeature()
6588     Remember "0", feature
6589     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6592     doc.ClearSelection2 True
6593     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6594     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6602     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6605     doc.ClearSelection2 True
6606     StartSketch "XY", Nothing, 0.0#
6607     p = LocalPoint(0.0#, 0.0#, 0.0#)
6608     q = LocalPoint(0.1#, 0.06#, 0.0#)
6609     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6610     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6612     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6613     EndEntity
6614     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6615     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6616     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6618     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6620     doc.SketchManager.InsertSketch True
6621     Set feature = NewestFeature()
6622     Remember "0", feature
6623     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6626     doc.ClearSelection2 True
6627     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
6628     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6637     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6640     doc.ClearSelection2 True
6641     StartSketch "XY", Nothing, 0.0#
6642     p = LocalPoint(0.0#, 0.0#, 0.0#)
6643     q = LocalPoint(0.1#, 0.06#, 0.0#)
6644     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6645     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6647     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6648     EndEntity
6649     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6650     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6651     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6653     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6655     doc.SketchManager.InsertSketch True
6656     Set feature = NewestFeature()
6657     Remember "0", feature
6658     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6661     doc.ClearSelection2 True
6662     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6663     Remember "1", feature
6664     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6667     doc.ClearSelection2 True
6668     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6669     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6670     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6679     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6682     doc.ClearSelection2 True
6683     StartSketch "XY", Nothing, 0.0#
6684     p = LocalPoint(0.0#, 0.0#, 0.0#)
6685     q = LocalPoint(0.1#, 0.06#, 0.0#)
6686     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6687     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6689     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6690     EndEntity
6691     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6692     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6693     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6695     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6697     doc.SketchManager.InsertSketch True
6698     Set feature = NewestFeature()
6699     Remember "0", feature
6700     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6703     doc.ClearSelection2 True
6704     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6705     Remember "1", feature
6706     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6709     doc.ClearSelection2 True
6710     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6711     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6712     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6721     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6724     doc.ClearSelection2 True
6725     StartSketch "XY", Nothing, 0.0#
6726     p = LocalPoint(0.0#, 0.0#, 0.0#)
6727     q = LocalPoint(0.1#, 0.06#, 0.0#)
6728     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6729     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6731     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6732     EndEntity
6733     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6734     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6735     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6737     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6739     doc.SketchManager.InsertSketch True
6740     Set feature = NewestFeature()
6741     Remember "0", feature
6742     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6743     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6745     doc.ClearSelection2 True
6746     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6747     Remember "1", feature
6748     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6749     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6751     doc.ClearSelection2 True
6752     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6753     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6754     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6763     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6766     doc.ClearSelection2 True
6767     StartSketch "XY", Nothing, 0.0#
6768     p = LocalPoint(0.0#, 0.0#, 0.0#)
6769     q = LocalPoint(0.1#, 0.06#, 0.0#)
6770     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6771     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6773     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6774     EndEntity
6775     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6776     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6777     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6779     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6781     doc.SketchManager.InsertSketch True
6782     Set feature = NewestFeature()
6783     Remember "0", feature
6784     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6787     doc.ClearSelection2 True
6788     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6789     Remember "1", feature
6790     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6793     doc.ClearSelection2 True
6794     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6795     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6796     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6805     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6808     doc.ClearSelection2 True
6809     StartSketch "XY", Nothing, 0.0#
6810     p = LocalPoint(0.0#, 0.0#, 0.0#)
6811     q = LocalPoint(0.1#, 0.06#, 0.0#)
6812     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6813     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6815     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6816     EndEntity
6817     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6818     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6819     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6821     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6823     doc.SketchManager.InsertSketch True
6824     Set feature = NewestFeature()
6825     Remember "0", feature
6826     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6827     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6829     doc.ClearSelection2 True
6830     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6831     Remember "1", feature
6832     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6835     doc.ClearSelection2 True
6836     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6837     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
6838     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
6848     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6851     doc.ClearSelection2 True
6852     StartSketch "XY", Nothing, 0.0#
6853     p = LocalPoint(0.0#, 0.0#, 0.0#)
6854     q = LocalPoint(0.1#, 0.06#, 0.0#)
6855     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6856     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6858     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6859     EndEntity
6860     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6861     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6862     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6864     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6866     doc.SketchManager.InsertSketch True
6867     Set feature = NewestFeature()
6868     Remember "0", feature
6869     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6872     doc.ClearSelection2 True
6873     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6874     Remember "1", feature
6875     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6878     doc.ClearSelection2 True
6879     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6880     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
6881     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6882     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
6892     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6893     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6895     doc.ClearSelection2 True
6896     StartSketch "XY", Nothing, 0.0#
6897     p = LocalPoint(0.0#, 0.0#, 0.0#)
6898     q = LocalPoint(0.1#, 0.06#, 0.0#)
6899     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6900     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6902     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6903     EndEntity
6904     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6905     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6906     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6908     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6910     doc.SketchManager.InsertSketch True
6911     Set feature = NewestFeature()
6912     Remember "0", feature
6913     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6914     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6916     doc.ClearSelection2 True
6917     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6918     Remember "1", feature
6919     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6922     doc.ClearSelection2 True
6923     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6924     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
6925     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6926     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6935     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6938     doc.ClearSelection2 True
6939     StartSketch "XY", Nothing, 0.0#
6940     p = LocalPoint(0.0#, 0.0#, 0.0#)
6941     q = LocalPoint(0.1#, 0.06#, 0.0#)
6942     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6943     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6945     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6946     EndEntity
6947     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6948     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6949     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6951     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6953     doc.SketchManager.InsertSketch True
6954     Set feature = NewestFeature()
6955     Remember "0", feature
6956     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6957     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6959     doc.ClearSelection2 True
6960     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6961     Remember "1", feature
6962     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6965     doc.ClearSelection2 True
6966     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6967     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
6968     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6981     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6984     doc.ClearSelection2 True
6985     StartSketch "XY", Nothing, 0.0#
6986     p = LocalPoint(0.0#, 0.0#, 0.0#)
6987     q = LocalPoint(0.1#, 0.06#, 0.0#)
6988     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6989     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6991     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6992     EndEntity
6993     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6994     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6995     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6997     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6999     doc.SketchManager.InsertSketch True
7000     Set feature = NewestFeature()
7001     Remember "0", feature
7002     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7005     doc.ClearSelection2 True
7006     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7007     Remember "1", feature
7008     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7011     doc.ClearSelection2 True
7012     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7013     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7014     Set flangeEdges(0) = segment
7015     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7016     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7017     Set flangeEdges(1) = segment
7018     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7019     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7020     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7021     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7030     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7033     doc.ClearSelection2 True
7034     StartSketch "XY", Nothing, 0.0#
7035     p = LocalPoint(0.0#, 0.0#, 0.0#)
7036     q = LocalPoint(0.1#, 0.06#, 0.0#)
7037     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7038     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7040     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7041     EndEntity
7042     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7043     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7044     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7046     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7048     doc.SketchManager.InsertSketch True
7049     Set feature = NewestFeature()
7050     Remember "0", feature
7051     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7054     doc.ClearSelection2 True
7055     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7056     Remember "1", feature
7057     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7060     doc.ClearSelection2 True
7061     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7062     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7063     Set flangeEdges(0) = segment
7064     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7065     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7066     Set flangeEdges(1) = segment
7067     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7068     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7069     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7070     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7079     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7080     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7082     doc.ClearSelection2 True
7083     StartSketch "XY", Nothing, 0.0#
7084     p = LocalPoint(0.0#, 0.0#, 0.0#)
7085     q = LocalPoint(0.1#, 0.06#, 0.0#)
7086     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7087     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7089     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7090     EndEntity
7091     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7092     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7093     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7095     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7097     doc.SketchManager.InsertSketch True
7098     Set feature = NewestFeature()
7099     Remember "0", feature
7100     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7103     doc.ClearSelection2 True
7104     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7105     Remember "1", feature
7106     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7109     doc.ClearSelection2 True
7110     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7111     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7112     Set flangeEdges(0) = segment
7113     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7114     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7115     Set flangeEdges(1) = segment
7116     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7117     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7118     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7119     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7128     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7131     doc.ClearSelection2 True
7132     StartSketch "XY", Nothing, 0.0#
7133     p = LocalPoint(0.0#, 0.0#, 0.0#)
7134     q = LocalPoint(0.1#, 0.06#, 0.0#)
7135     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7136     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7138     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7139     EndEntity
7140     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7141     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7142     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7144     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7146     doc.SketchManager.InsertSketch True
7147     Set feature = NewestFeature()
7148     Remember "0", feature
7149     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7152     doc.ClearSelection2 True
7153     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7154     Remember "1", feature
7155     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7158     doc.ClearSelection2 True
7159     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7160     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7161     Set flangeEdges(0) = segment
7162     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7163     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7164     Set flangeEdges(1) = segment
7165     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7166     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7167     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7168     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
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
7198     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7201     doc.ClearSelection2 True
7202     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7203     Remember "1", feature
7204     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7207     doc.ClearSelection2 True
7208     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7209     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7210     Set flangeEdges(0) = segment
7211     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7212     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7213     Set flangeEdges(1) = segment
7214     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7215     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7216     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7217     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7226     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7229     doc.ClearSelection2 True
7230     StartSketch "XY", Nothing, 0.0#
7231     p = LocalPoint(0.0#, 0.0#, 0.0#)
7232     q = LocalPoint(0.1#, 0.06#, 0.0#)
7233     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7234     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7236     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7237     EndEntity
7238     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7239     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7240     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7242     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7244     doc.SketchManager.InsertSketch True
7245     Set feature = NewestFeature()
7246     Remember "0", feature
7247     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7250     doc.ClearSelection2 True
7251     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7252     Remember "1", feature
7253     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7256     doc.ClearSelection2 True
7257     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7258     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7259     Set flangeEdges(0) = segment
7260     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7261     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7262     Set flangeEdges(1) = segment
7263     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7264     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7265     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7266     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7275     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7278     doc.ClearSelection2 True
7279     StartSketch "XY", Nothing, 0.0#
7280     p = LocalPoint(0.0#, 0.0#, 0.0#)
7281     q = LocalPoint(0.1#, 0.06#, 0.0#)
7282     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7283     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7285     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7286     EndEntity
7287     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7288     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7289     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7291     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7293     doc.SketchManager.InsertSketch True
7294     Set feature = NewestFeature()
7295     Remember "0", feature
7296     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7299     doc.ClearSelection2 True
7300     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7301     Remember "1", feature
7302     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7303     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7305     doc.ClearSelection2 True
7306     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7307     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7308     Remember "2", feature
7309     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7310     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7312     doc.ClearSelection2 True
7313     p = Array(0.05#, 0.06#, 0.022#)
7314     p(2) = FlangeTop(p(2), 2, 1)
7315     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1)
7316     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7325     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7328     doc.ClearSelection2 True
7329     StartSketch "XY", Nothing, 0.0#
7330     p = LocalPoint(0.0#, 0.0#, 0.0#)
7331     q = LocalPoint(0.1#, 0.06#, 0.0#)
7332     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7333     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7335     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7336     EndEntity
7337     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7338     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7339     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7341     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7343     doc.SketchManager.InsertSketch True
7344     Set feature = NewestFeature()
7345     Remember "0", feature
7346     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7347     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7349     doc.ClearSelection2 True
7350     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7351     Remember "1", feature
7352     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7355     doc.ClearSelection2 True
7356     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7357     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7358     Remember "2", feature
7359     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7362     doc.ClearSelection2 True
7363     p = Array(0.05#, 0.06#, 0.022#)
7364     p(2) = FlangeTop(p(2), 2, 1)
7365     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1)
7366     Remember "3", feature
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
7387     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7388     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7390     doc.ClearSelection2 True
7391     StartSketch "XY", Nothing, 0.0#
7392     p = LocalPoint(0.0#, 0.0#, 0.0#)
7393     q = LocalPoint(0.1#, 0.06#, 0.0#)
7394     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7395     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7397     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7398     EndEntity
7399     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7400     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7401     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7403     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7405     doc.SketchManager.InsertSketch True
7406     Set feature = NewestFeature()
7407     Remember "0", feature
7408     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7411     doc.ClearSelection2 True
7412     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7413     Remember "1", feature
7414     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7415     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7417     doc.ClearSelection2 True
7418     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7419     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7420     Remember "2", feature
7421     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7424     doc.ClearSelection2 True
7425     p = Array(0.05#, 0.06#, 0.022#)
7426     p(2) = FlangeTop(p(2), 2, 1)
7427     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1)
7428     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7437     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7440     doc.ClearSelection2 True
7441     StartSketch "XY", Nothing, 0.0#
7442     p = LocalPoint(0.0#, 0.0#, 0.0#)
7443     q = LocalPoint(0.1#, 0.06#, 0.0#)
7444     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7445     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7447     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7448     EndEntity
7449     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7450     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7451     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7453     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7455     doc.SketchManager.InsertSketch True
7456     Set feature = NewestFeature()
7457     Remember "0", feature
7458     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7459     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7461     doc.ClearSelection2 True
7462     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7463     Remember "1", feature
7464     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7465     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7467     doc.ClearSelection2 True
7468     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7469     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7470     Remember "2", feature
7471     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7474     doc.ClearSelection2 True
7475     p = Array(0.05#, 0.06#, 0.022#)
7476     p(2) = FlangeTop(p(2), 2, 1)
7477     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1)
7478     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7487     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7490     doc.ClearSelection2 True
7491     StartSketch "XY", Nothing, 0.0#
7492     p = LocalPoint(0.0#, 0.0#, 0.0#)
7493     q = LocalPoint(0.1#, 0.06#, 0.0#)
7494     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7495     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7497     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7498     EndEntity
7499     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7500     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7501     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7503     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7505     doc.SketchManager.InsertSketch True
7506     Set feature = NewestFeature()
7507     Remember "0", feature
7508     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7509     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7511     doc.ClearSelection2 True
7512     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7513     Remember "1", feature
7514     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7517     doc.ClearSelection2 True
7518     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7519     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7520     Set flangeEdges(0) = segment
7521     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7522     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7523     Set flangeEdges(1) = segment
7524     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7525     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7526     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7527     Remember "2", feature
7528     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7531     doc.ClearSelection2 True
7532     Set feature = FoldedFlatPattern()
7533     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7542     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7543     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7545     doc.ClearSelection2 True
7546     StartSketch "XY", Nothing, 0.0#
7547     p = LocalPoint(0.0#, 0.0#, 0.0#)
7548     q = LocalPoint(0.1#, 0.06#, 0.0#)
7549     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7550     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7552     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7553     EndEntity
7554     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7555     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7556     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7558     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7560     doc.SketchManager.InsertSketch True
7561     Set feature = NewestFeature()
7562     Remember "0", feature
7563     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7564     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7566     doc.ClearSelection2 True
7567     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7568     Remember "1", feature
7569     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7572     doc.ClearSelection2 True
7573     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7574     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
7575     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7584     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7585     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7587     doc.ClearSelection2 True
7588     StartSketch "XY", Nothing, 0.0#
7589     p = LocalPoint(0.0#, 0.0#, 0.0#)
7590     q = LocalPoint(0.1#, 0.06#, 0.0#)
7591     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7592     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7594     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7595     EndEntity
7596     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7597     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7598     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7600     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7602     doc.SketchManager.InsertSketch True
7603     Set feature = NewestFeature()
7604     Remember "0", feature
7605     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7606     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7608     doc.ClearSelection2 True
7609     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7610     Remember "1", feature
7611     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7614     doc.ClearSelection2 True
7615     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7616     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7617     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7626     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7629     doc.ClearSelection2 True
7630     StartSketch "XY", Nothing, 0.0#
7631     p = LocalPoint(0.0#, 0.0#, 0.0#)
7632     q = LocalPoint(0.1#, 0.06#, 0.0#)
7633     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7634     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7636     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7637     EndEntity
7638     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7639     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7640     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7642     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7644     doc.SketchManager.InsertSketch True
7645     Set feature = NewestFeature()
7646     Remember "0", feature
7647     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7650     doc.ClearSelection2 True
7651     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7652     Remember "1", feature
7653     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7656     doc.ClearSelection2 True
7657     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7658     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7659     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7668     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7671     doc.ClearSelection2 True
7672     StartSketch "XY", Nothing, 0.0#
7673     p = LocalPoint(0.0#, 0.0#, 0.0#)
7674     q = LocalPoint(0.1#, 0.06#, 0.0#)
7675     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7676     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7678     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7679     EndEntity
7680     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7681     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7682     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7684     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7686     doc.SketchManager.InsertSketch True
7687     Set feature = NewestFeature()
7688     Remember "0", feature
7689     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7692     doc.ClearSelection2 True
7693     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7694     Remember "1", feature
7695     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7698     doc.ClearSelection2 True
7699     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7700     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
7701     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7709     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7712     doc.ClearSelection2 True
7713     StartSketch "XY", Nothing, 0.0#
7714     p = LocalPoint(0.0#, 0.0#, 0.0#)
7715     q = LocalPoint(0.1#, 0.06#, 0.0#)
7716     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7717     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7719     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7720     EndEntity
7721     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7722     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7723     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7725     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7727     doc.SketchManager.InsertSketch True
7728     Set feature = NewestFeature()
7729     Remember "0", feature
7730     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7733     doc.ClearSelection2 True
7734     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7735     Remember "1", feature
7736     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7737     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7739     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7741     doc.ClearSelection2 True
7742     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7743     Set feature = BreakCornerFeature(0.003#)
7744     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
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
7779     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7782     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7784     doc.ClearSelection2 True
7785     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7786     Set feature = BreakCornerFeature(0.005#)
7787     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7795     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7798     doc.ClearSelection2 True
7799     StartSketch "XY", Nothing, 0.0#
7800     p = LocalPoint(0.0#, 0.0#, 0.0#)
7801     q = LocalPoint(0.1#, 0.06#, 0.0#)
7802     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7803     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7805     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7806     EndEntity
7807     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7808     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7809     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7811     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7813     doc.SketchManager.InsertSketch True
7814     Set feature = NewestFeature()
7815     Remember "0", feature
7816     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7817     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7819     doc.ClearSelection2 True
7820     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7821     Remember "1", feature
7822     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7825     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7827     doc.ClearSelection2 True
7828     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
7829     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
7830     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
7831     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
7832     Set feature = BreakCornerFeature(0.003#)
7833     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7842     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7845     doc.ClearSelection2 True
7846     StartSketch "XY", Nothing, 0.0#
7847     p = LocalPoint(0.0#, 0.0#, 0.0#)
7848     q = LocalPoint(0.1#, 0.06#, 0.0#)
7849     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7850     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7852     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7853     EndEntity
7854     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7855     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7856     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7858     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7860     doc.SketchManager.InsertSketch True
7861     Set feature = NewestFeature()
7862     Remember "0", feature
7863     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7866     doc.ClearSelection2 True
7867     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7868     Remember "1", feature
7869     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7870     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7872     doc.ClearSelection2 True
7873     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7874     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7876     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7877     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
7915     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7916     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7918     doc.ClearSelection2 True
7919     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7920     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7922     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7923     Remember "hole", feature
7924     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7927     doc.ClearSelection2 True
7928     Set axis1 = WorldAxis(1, 0, 0)
7929     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7931     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7933     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7935     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7936     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7938     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7940     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
7941     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7952     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7955     doc.ClearSelection2 True
7956     StartSketch "XY", Nothing, 0.0#
7957     p = LocalPoint(0.0#, 0.0#, 0.0#)
7958     q = LocalPoint(0.1#, 0.06#, 0.0#)
7959     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7960     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7962     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7963     EndEntity
7964     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7965     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7966     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7968     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7970     doc.SketchManager.InsertSketch True
7971     Set feature = NewestFeature()
7972     Remember "0", feature
7973     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7976     doc.ClearSelection2 True
7977     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7978     Remember "1", feature
7979     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7982     doc.ClearSelection2 True
7983     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7984     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7986     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7987     Remember "hole", feature
7988     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7991     doc.ClearSelection2 True
7992     Set axis1 = WorldAxis(1, 0, 0)
7993     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7995     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7997     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7999     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8000     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8002     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8004     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8005     Remember "pattern", feature
8006     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8009     doc.ClearSelection2 True
8010     Set feature = ReferencePlane("YZ", 0.05#)
8011     Remember "4", feature
8012     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8015     doc.ClearSelection2 True
8016     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8018     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8020     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8021     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8023     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8024     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8026     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8028     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8029     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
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
8067     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8070     doc.ClearSelection2 True
8071     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8072     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8074     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8075     Remember "hole", feature
8076     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8079     doc.ClearSelection2 True
8080     Set axis1 = WorldAxis(1, 0, 0)
8081     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8083     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8085     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8087     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8088     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8090     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8092     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8093     Remember "pattern", feature
8094     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8097     doc.ClearSelection2 True
8098     Set feature = ReferencePlane("YZ", 0.05#)
8099     Remember "4", feature
8100     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8103     doc.ClearSelection2 True
8104     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8106     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8108     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8109     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8111     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8112     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8114     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8116     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8117     Remember "5", feature
8118     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8121     doc.ClearSelection2 True
8122     Set feature = FoldedFlatPattern()
8123     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8129     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8132     doc.ClearSelection2 True
8133     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8134     Set feature = InsertComponent("P01a", "block", transform, True)
8135     Remember "0", feature
8136     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8139     doc.ClearSelection2 True
8140     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8141     Set feature = InsertComponent("P02a", "ring", transform, False)
8142     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
8148     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8151     doc.ClearSelection2 True
8152     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8153     Set feature = InsertComponent("P01a", "block", transform, True)
8154     Remember "0", feature
8155     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8158     doc.ClearSelection2 True
8159     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8160     Set feature = InsertComponent("P02a", "ring", transform, False)
8161     Remember "1", feature
8162     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8165     doc.ClearSelection2 True
8166     Set feature = components("block")
8167     Ground feature, False
8168     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8174     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8175     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8177     doc.ClearSelection2 True
8178     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8179     Set feature = InsertComponent("P01a", "block", transform, True)
8180     Remember "0", feature
8181     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8184     doc.ClearSelection2 True
8185     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8186     Set feature = InsertComponent("P02a", "ring", transform, False)
8187     Remember "1", feature
8188     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8191     doc.ClearSelection2 True
8192     Set feature = components("ring")
8193     Ground feature, True
8194     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8200     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8201     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8203     doc.ClearSelection2 True
8204     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8205     Set feature = InsertComponent("P01a", "block", transform, True)
8206     Remember "0", feature
8207     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8210     doc.ClearSelection2 True
8211     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8212     Set feature = InsertComponent("P02a", "ring", transform, False)
8213     Remember "1", feature
8214     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8215     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8217     doc.ClearSelection2 True
8218     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8220     feature.Visible = 0
8221     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8227     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8230     doc.ClearSelection2 True
8231     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8232     Set feature = InsertComponent("P01a", "block", transform, True)
8233     Remember "0", feature
8234     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8237     doc.ClearSelection2 True
8238     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8239     Set feature = InsertComponent("P02a", "ring", transform, False)
8240     Remember "1", feature
8241     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8244     doc.ClearSelection2 True
8245     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8247     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8248     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8254     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8257     doc.ClearSelection2 True
8258     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8259     Set feature = InsertComponent("P01a", "block", transform, True)
8260     Remember "0", feature
8261     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8264     doc.ClearSelection2 True
8265     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8266     Set feature = InsertComponent("P02a", "ring", transform, False)
8267     Remember "1", feature
8268     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8271     doc.ClearSelection2 True
8272     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8274     doc.ClearSelection2 True
8275     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8276     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8277     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8278     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8284     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8287     doc.ClearSelection2 True
8288     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8289     Set feature = InsertComponent("P01a", "block", transform, True)
8290     Remember "0", feature
8291     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8292     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8294     doc.ClearSelection2 True
8295     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8296     Set feature = InsertComponent("P02a", "ring", transform, False)
8297     Remember "1", feature
8298     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8299     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8301     doc.ClearSelection2 True
8302     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8304     doc.ClearSelection2 True
8305     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8306     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8307     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8308     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
8314     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8317     doc.ClearSelection2 True
8318     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8319     Set feature = InsertComponent("P01a", "block", transform, True)
8320     Remember "0", feature
8321     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8324     doc.ClearSelection2 True
8325     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8326     Set feature = InsertComponent("P02a", "ring", transform, False)
8327     Remember "1", feature
8328     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8329     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8331     doc.ClearSelection2 True
8332     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8334     doc.ClearSelection2 True
8335     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8336     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8337     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8338     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8344     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8347     doc.ClearSelection2 True
8348     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8349     Set feature = InsertComponent("P01a", "block", transform, True)
8350     Remember "0", feature
8351     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8354     doc.ClearSelection2 True
8355     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8356     Set feature = InsertComponent("P02a", "ring", transform, False)
8357     Remember "1", feature
8358     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8361     doc.ClearSelection2 True
8362     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8364     doc.ClearSelection2 True
8365     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8366     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8367     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8368     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8374     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8377     doc.ClearSelection2 True
8378     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8379     Set feature = InsertComponent("P01a", "block", transform, True)
8380     Remember "0", feature
8381     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8384     doc.ClearSelection2 True
8385     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8386     Set feature = InsertComponent("P02a", "ring", transform, False)
8387     Remember "1", feature
8388     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8391     doc.ClearSelection2 True
8392     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8394     doc.ClearSelection2 True
8395     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8396     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8397     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8398     Remember "2", feature
End Sub

Private Sub Build84()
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
8418     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8419     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8421     doc.ClearSelection2 True
8422     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8424     doc.ClearSelection2 True
8425     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8426     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8427     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
8428     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
8434     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8435     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8437     doc.ClearSelection2 True
8438     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8439     Set feature = InsertComponent("P03a", "P03a", transform, True)
8440     Remember "0", feature
8441     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8444     doc.ClearSelection2 True
8445     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8446     Set feature = InsertComponent("P16a", "P16a", transform, False)
8447     Remember "1", feature
8448     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8451     doc.ClearSelection2 True
8452     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8454     doc.ClearSelection2 True
8455     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8456     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8457     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8458     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8460     doc.ClearSelection2 True
8461     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8462     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8463     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8464     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
8470     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8473     doc.ClearSelection2 True
8474     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8475     Set feature = InsertComponent("P03a", "P03a", transform, True)
8476     Remember "0", feature
8477     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8478     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8480     doc.ClearSelection2 True
8481     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8482     Set feature = InsertComponent("P16a", "P16a", transform, False)
8483     Remember "1", feature
8484     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8487     doc.ClearSelection2 True
8488     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8490     doc.ClearSelection2 True
8491     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8492     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8493     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8494     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8496     doc.ClearSelection2 True
8497     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8498     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8499     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8500     Remember "2", feature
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
8512     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8515     doc.ClearSelection2 True
8516     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8517     Set feature = InsertComponent("P01a", "P01a", transform, True)
8518     Remember "0", feature
8519     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8522     doc.ClearSelection2 True
8523     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8524     Set feature = InsertComponent("P16a", "P16a", transform, False)
8525     Remember "1", feature
8526     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8527     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8529     doc.ClearSelection2 True
8530     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8531     tangentTry = 0
8532     tangentAlign = 1
8533     tangentLog = ""
8534     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8536         doc.ClearSelection2 True
8537         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8538         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8539         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8540         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
8541         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8542         If tangentOk Then Exit Do
8543         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
8544         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8546         doc.EditUndo2 1
8547         tangentAlign = 1 - tangentAlign
8548         tangentTry = tangentTry + 1
    Loop
8550     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8551     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8552     Remember "2", feature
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
8564     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8567     doc.ClearSelection2 True
8568     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8569     Set feature = InsertComponent("P01a", "P01a", transform, True)
8570     Remember "0", feature
8571     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8574     doc.ClearSelection2 True
8575     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8576     Set feature = InsertComponent("P16a", "P16a", transform, False)
8577     Remember "1", feature
8578     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8579     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8581     doc.ClearSelection2 True
8582     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8583     tangentTry = 0
8584     tangentAlign = 0
8585     tangentLog = ""
8586     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8588         doc.ClearSelection2 True
8589         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8590         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8591         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8592         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
8593         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8594         If tangentOk Then Exit Do
8595         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
8596         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8598         doc.EditUndo2 1
8599         tangentAlign = 1 - tangentAlign
8600         tangentTry = tangentTry + 1
    Loop
8602     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8603     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8604     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8613     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8614     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8616     doc.ClearSelection2 True
8617     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8618     Set feature = InsertComponent("P01a", "block", transform, True)
8619     Remember "0", feature
8620     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8621     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8623     doc.ClearSelection2 True
8624     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8625     Set feature = InsertComponent("P02a", "ring", transform, False)
8626     Remember "1", feature
8627     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8630     doc.ClearSelection2 True
8631     Set axis1 = WorldAxis(1, 0, 0)
8632     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8634     doc.ClearSelection2 True
8635     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8637     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8639     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8641     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8643     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8645     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8647     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8648     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8657     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8660     doc.ClearSelection2 True
8661     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8662     Set feature = InsertComponent("P01a", "block", transform, True)
8663     Remember "0", feature
8664     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8667     doc.ClearSelection2 True
8668     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8669     Set feature = InsertComponent("P02a", "ring", transform, False)
8670     Remember "1", feature
8671     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8672     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8674     doc.ClearSelection2 True
8675     Set axis1 = WorldAxis(1, 0, 0)
8676     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8678     doc.ClearSelection2 True
8679     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8681     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8683     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8685     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8687     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8689     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8691     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8692     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
8698     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8701     doc.ClearSelection2 True
8702     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8703     Set feature = InsertComponent("P01a", "block", transform, True)
8704     Remember "0", feature
8705     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8708     doc.ClearSelection2 True
8709     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8710     Set feature = InsertComponent("P02a", "ring", transform, False)
8711     Remember "1", feature
8712     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8713     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8715     doc.ClearSelection2 True
8716     AddConfigurationState "second", Array("ring"), "master"
8717     Set feature = lastFeature
8718     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
8724     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8725     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8727     doc.ClearSelection2 True
8728     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8729     Set feature = InsertComponent("P01a", "block", transform, True)
8730     Remember "0", feature
8731     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8734     doc.ClearSelection2 True
8735     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8736     Set feature = InsertComponent("P02a", "ring", transform, False)
8737     Remember "1", feature
8738     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8741     doc.ClearSelection2 True
8742     AddConfigurationState "second", Array("ring"), "second"
8743     Set feature = lastFeature
8744     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
8750     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8753     doc.ClearSelection2 True
8754     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8755     Set feature = InsertComponent("P01a", "block", transform, True)
8756     Remember "0", feature
8757     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8760     doc.ClearSelection2 True
8761     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8762     Set feature = InsertComponent("P02a", "ring", transform, False)
8763     Remember "1", feature
8764     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8765     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8767     doc.ClearSelection2 True
8768     AddDisplayStateState "View1", Array("ring"), "Default"
8769     Set feature = lastFeature
8770     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
8776     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8777     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8779     doc.ClearSelection2 True
8780     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8781     Set feature = InsertComponent("P01a", "block", transform, True)
8782     Remember "0", feature
8783     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8786     doc.ClearSelection2 True
8787     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8788     Set feature = InsertComponent("P02a", "ring", transform, False)
8789     Remember "1", feature
8790     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8791     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8793     doc.ClearSelection2 True
8794     AddDisplayStateState "View1", Array("ring"), "View1"
8795     Set feature = lastFeature
8796     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
8803     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8804     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8806     doc.ClearSelection2 True
8807     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8808     Set feature = InsertComponent("P01a", "block", transform, True)
8809     Remember "0", feature
8810     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8811     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8813     doc.ClearSelection2 True
8814     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8815     Set feature = InsertComponent("P02a", "ring", transform, False)
8816     Remember "1", feature
8817     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
8818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8820     doc.ClearSelection2 True
8821     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8823     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8825     doc.GraphicsRedraw2
8826     Set feature = lastFeature
8827     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
8834     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8835     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8837     doc.ClearSelection2 True
8838     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8839     Set feature = InsertComponent("P01a", "block", transform, True)
8840     Remember "0", feature
8841     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8842     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8844     doc.ClearSelection2 True
8845     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8846     Set feature = InsertComponent("P02a", "ring", transform, False)
8847     Remember "1", feature
8848     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
8849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8851     doc.ClearSelection2 True
8852     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8854     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8856     doc.GraphicsRedraw2
8857     Set feature = lastFeature
8858     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8865     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
8866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8868     doc.ClearSelection2 True
8869     StartSketch "XZ", Nothing, 0.0#
8870     p = LocalPoint(0.0#, 0.0#, 0.0#)
8871     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
8872     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8874     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
8875     EndEntity
8876     Require segment, "Sketch entity creation failed"
8877     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8879     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8881     doc.SketchManager.InsertSketch True
8882     Set feature = NewestFeature()
8883     Remember "axis_circle", feature
8884     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
8885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8887     doc.ClearSelection2 True
8888     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
8889     Remember "curve", feature
8890     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
8891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8893     doc.ClearSelection2 True
8894     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
8895     Remember "profile_plane", feature
8896     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
8897     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8899     doc.ClearSelection2 True
8900     StartSketchOnFeature Ref("profile_plane")
8901     p = LocalPoint(0.01#, 0.0#, 0.0#)
8902     ProfileCentre p
8903     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
8904     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8906     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
8907     EndEntity
8908     Require segment, "Sketch entity creation failed"
8909     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
8910     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
8912     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8914     doc.SketchManager.InsertSketch True
8915     Set feature = NewestFeature()
8916     Remember "profile", feature
8917     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
8918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8920     doc.ClearSelection2 True
8921     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8923     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8924     Set feature = Ref("curve")
8925     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8927     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8928     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8935     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
8936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8938     doc.ClearSelection2 True
8939     StartSketch "XZ", Nothing, 0.0#
8940     p = LocalPoint(0.0#, 0.0#, 0.0#)
8941     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
8942     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8944     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
8945     EndEntity
8946     Require segment, "Sketch entity creation failed"
8947     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8949     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8951     doc.SketchManager.InsertSketch True
8952     Set feature = NewestFeature()
8953     Remember "axis_circle", feature
8954     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
8955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8957     doc.ClearSelection2 True
8958     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
8959     Remember "curve", feature
8960     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
8961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8963     doc.ClearSelection2 True
8964     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
8965     Remember "profile_plane", feature
8966     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
8967     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8969     doc.ClearSelection2 True
8970     StartSketchOnFeature Ref("profile_plane")
8971     p = LocalPoint(0.01#, 0.0#, 0.0#)
8972     ProfileCentre p
8973     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
8974     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8976     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
8977     EndEntity
8978     Require segment, "Sketch entity creation failed"
8979     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
8980     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
8982     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8984     doc.SketchManager.InsertSketch True
8985     Set feature = NewestFeature()
8986     Remember "profile", feature
8987     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
8988     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8990     doc.ClearSelection2 True
8991     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8993     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8994     Set feature = Ref("curve")
8995     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8997     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8998     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9005     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9008     doc.ClearSelection2 True
9009     StartSketch "XZ", Nothing, 0.0#
9010     p = LocalPoint(0.0#, 0.0#, 0.0#)
9011     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9012     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9014     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9015     EndEntity
9016     Require segment, "Sketch entity creation failed"
9017     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9019     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9021     doc.SketchManager.InsertSketch True
9022     Set feature = NewestFeature()
9023     Remember "axis_circle", feature
9024     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9027     doc.ClearSelection2 True
9028     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9029     Remember "curve", feature
9030     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9033     doc.ClearSelection2 True
9034     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9035     Remember "profile_plane", feature
9036     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9037     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9039     doc.ClearSelection2 True
9040     StartSketchOnFeature Ref("profile_plane")
9041     p = LocalPoint(0.01#, 0.0#, 0.0#)
9042     ProfileCentre p
9043     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9044     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9046     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9047     EndEntity
9048     Require segment, "Sketch entity creation failed"
9049     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9050     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9052     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9054     doc.SketchManager.InsertSketch True
9055     Set feature = NewestFeature()
9056     Remember "profile", feature
9057     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9060     doc.ClearSelection2 True
9061     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9063     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9064     Set feature = Ref("curve")
9065     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9067     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9068     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9075     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9076     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9078     doc.ClearSelection2 True
9079     StartSketch "XZ", Nothing, 0.0#
9080     p = LocalPoint(0.0#, 0.0#, 0.0#)
9081     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9082     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9084     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9085     EndEntity
9086     Require segment, "Sketch entity creation failed"
9087     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9089     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9091     doc.SketchManager.InsertSketch True
9092     Set feature = NewestFeature()
9093     Remember "axis_circle", feature
9094     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9097     doc.ClearSelection2 True
9098     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9099     Remember "curve", feature
9100     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9103     doc.ClearSelection2 True
9104     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9105     Remember "profile_plane", feature
9106     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9107     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9109     doc.ClearSelection2 True
9110     StartSketchOnFeature Ref("profile_plane")
9111     p = LocalPoint(0.01#, 0.0#, 0.0#)
9112     ProfileCentre p
9113     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9114     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9116     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9117     EndEntity
9118     Require segment, "Sketch entity creation failed"
9119     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9120     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9122     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9124     doc.SketchManager.InsertSketch True
9125     Set feature = NewestFeature()
9126     Remember "profile", feature
9127     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9130     doc.ClearSelection2 True
9131     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9133     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9134     Set feature = Ref("curve")
9135     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9137     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9138     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9145     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9146     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9148     doc.ClearSelection2 True
9149     StartSketch "XZ", Nothing, 0.0#
9150     p = LocalPoint(0.0#, 0.0#, 0.0#)
9151     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9152     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9154     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9155     EndEntity
9156     Require segment, "Sketch entity creation failed"
9157     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9159     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9161     doc.SketchManager.InsertSketch True
9162     Set feature = NewestFeature()
9163     Remember "axis_circle", feature
9164     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9167     doc.ClearSelection2 True
9168     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9169     Remember "curve", feature
9170     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9173     doc.ClearSelection2 True
9174     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9175     Remember "profile_plane", feature
9176     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9179     doc.ClearSelection2 True
9180     StartSketchOnFeature Ref("profile_plane")
9181     p = LocalPoint(0.01#, 0.0#, 0.0#)
9182     ProfileCentre p
9183     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9184     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9186     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9187     EndEntity
9188     Require segment, "Sketch entity creation failed"
9189     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9190     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9192     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9194     doc.SketchManager.InsertSketch True
9195     Set feature = NewestFeature()
9196     Remember "profile", feature
9197     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9200     doc.ClearSelection2 True
9201     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9203     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9204     Set feature = Ref("curve")
9205     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9207     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9208     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9215     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9218     doc.ClearSelection2 True
9219     StartSketch "XZ", Nothing, 0.0#
9220     p = LocalPoint(0.0#, 0.0#, 0.0#)
9221     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9222     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9224     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9225     EndEntity
9226     Require segment, "Sketch entity creation failed"
9227     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9229     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9231     doc.SketchManager.InsertSketch True
9232     Set feature = NewestFeature()
9233     Remember "axis_circle", feature
9234     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9237     doc.ClearSelection2 True
9238     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9239     Remember "curve", feature
9240     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9243     doc.ClearSelection2 True
9244     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9245     Remember "profile_plane", feature
9246     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9249     doc.ClearSelection2 True
9250     StartSketchOnFeature Ref("profile_plane")
9251     p = LocalPoint(0.01#, 0.0#, 0.0#)
9252     ProfileCentre p
9253     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9254     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9256     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9257     EndEntity
9258     Require segment, "Sketch entity creation failed"
9259     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9260     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9262     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9264     doc.SketchManager.InsertSketch True
9265     Set feature = NewestFeature()
9266     Remember "profile", feature
9267     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9270     doc.ClearSelection2 True
9271     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9273     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9274     Set feature = Ref("curve")
9275     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9277     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9278     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9285     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9286     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9288     doc.ClearSelection2 True
9289     StartSketch "XZ", Nothing, 0.0#
9290     p = LocalPoint(0.0#, 0.0#, 0.0#)
9291     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9292     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9294     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9295     EndEntity
9296     Require segment, "Sketch entity creation failed"
9297     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9299     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9301     doc.SketchManager.InsertSketch True
9302     Set feature = NewestFeature()
9303     Remember "axis_circle", feature
9304     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
9305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9307     doc.ClearSelection2 True
9308     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9309     Remember "curve", feature
9310     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9313     doc.ClearSelection2 True
9314     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9315     Remember "profile_plane", feature
9316     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9319     doc.ClearSelection2 True
9320     StartSketchOnFeature Ref("profile_plane")
9321     p = LocalPoint(0.01#, 0.0#, 0.0#)
9322     ProfileCentre p
9323     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9324     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9326     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9327     EndEntity
9328     Require segment, "Sketch entity creation failed"
9329     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9330     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9332     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9334     doc.SketchManager.InsertSketch True
9335     Set feature = NewestFeature()
9336     Remember "profile", feature
9337     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9340     doc.ClearSelection2 True
9341     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9343     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9344     Set feature = Ref("curve")
9345     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9347     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9348     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9355     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9356     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9358     doc.ClearSelection2 True
9359     StartSketch "XZ", Nothing, 0.0#
9360     p = LocalPoint(0.0#, 0.0#, 0.0#)
9361     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9362     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9364     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9365     EndEntity
9366     Require segment, "Sketch entity creation failed"
9367     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9369     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9371     doc.SketchManager.InsertSketch True
9372     Set feature = NewestFeature()
9373     Remember "axis_circle", feature
9374     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9375     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9377     doc.ClearSelection2 True
9378     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
9379     Remember "curve", feature
9380     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9383     doc.ClearSelection2 True
9384     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9385     Remember "profile_plane", feature
9386     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9387     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9389     doc.ClearSelection2 True
9390     StartSketchOnFeature Ref("profile_plane")
9391     p = LocalPoint(0.01#, 0.0#, 0.0#)
9392     ProfileCentre p
9393     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9394     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9396     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9397     EndEntity
9398     Require segment, "Sketch entity creation failed"
9399     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9400     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9402     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9404     doc.SketchManager.InsertSketch True
9405     Set feature = NewestFeature()
9406     Remember "profile", feature
9407     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9410     doc.ClearSelection2 True
9411     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9413     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9414     Set feature = Ref("curve")
9415     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9417     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9418     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9427     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9428     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9430     doc.ClearSelection2 True
9431     StartSketch "XZ", Nothing, 0.0#
9432     p = LocalPoint(0.0#, 0.0#, 0.0#)
9433     q = LocalPoint(0.04#, 0.0#, 0.0#)
9434     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9435     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9437     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9438     EndEntity
9439     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9441     segment.ConstructionGeometry = False
9442     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9443     p = LocalPoint(0.04#, 0.0#, 0.0#)
9444     q = LocalPoint(0.04#, 0.0#, 0.005#)
9445     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9446     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9448     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9449     EndEntity
9450     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9452     segment.ConstructionGeometry = False
9453     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9454     p = LocalPoint(0.04#, 0.0#, 0.005#)
9455     q = LocalPoint(0.005#, 0.0#, 0.005#)
9456     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9457     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9459     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9460     EndEntity
9461     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9463     segment.ConstructionGeometry = False
9464     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9465     p = LocalPoint(0.005#, 0.0#, 0.005#)
9466     q = LocalPoint(0.005#, 0.0#, 0.03#)
9467     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9468     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9470     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9471     EndEntity
9472     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9474     segment.ConstructionGeometry = False
9475     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9476     p = LocalPoint(0.005#, 0.0#, 0.03#)
9477     q = LocalPoint(0.0#, 0.0#, 0.03#)
9478     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9479     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9481     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9482     EndEntity
9483     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9485     segment.ConstructionGeometry = False
9486     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9487     p = LocalPoint(0.0#, 0.0#, 0.03#)
9488     q = LocalPoint(0.0#, 0.0#, 0.0#)
9489     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9490     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9492     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9493     EndEntity
9494     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9496     segment.ConstructionGeometry = False
9497     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9499     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9501     doc.SketchManager.InsertSketch True
9502     Set feature = NewestFeature()
9503     Remember "0", feature
9504     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9505     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9507     doc.ClearSelection2 True
9508     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9510     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9512     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9513     Remember "1", feature
9514     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9517     doc.ClearSelection2 True
9518     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
9519     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9521     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9522     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
9527     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
9528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9530     doc.ClearSelection2 True
9531     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
9532     Set feature = doc
9533     Remember "0", feature
End Sub
