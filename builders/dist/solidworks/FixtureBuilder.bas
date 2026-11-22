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
197     SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
198     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
199     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
202     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
203     On Error Resume Next
204     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
205     Resume Cleanup
Cleanup:
207     On Error Resume Next
208     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
210     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
211     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
212     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
214     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
215     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
216     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
218     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
219     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
220     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
222     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
223     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
224     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
226     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
227     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
228     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
238     On Error GoTo Failed
239     Set doc = Nothing
240     Set loadedDocs = Nothing
241     started = Timer
242     identity = DesignId(index)
243     currentIdentity = identity
244     Set mitigations = CreateObject("Scripting.Dictionary")
245     Set primaryFailures = CreateObject("Scripting.Dictionary")
246     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
247     matrixLogged = False
248     drivenCount = 0
249     Set widthDimension = Nothing
250     apiInputs = "": callInputs = ""
251     stepLabel = identity & ": preflight"
252     status = "failed"
253     files = "[]"
254     currentFolder = folder
255     message = Unsupported(index)
256     If Len(message) = 0 Then message = MissingDependency(index, folder)
257     If Len(message) = 0 Then message = VersionGate(index, major)
258     If major < 26 Then message = "needs SolidWorks 2018+"
259     If Len(message) > 0 Then
260         status = "not_scripted"
261         GoTo Finished
    End If
263     Set refs = CreateObject("Scripting.Dictionary")
264     Set components = CreateObject("Scripting.Dictionary")
265     Set stateChecks = New Collection
266     Set loadedDocs = New Collection
267     Set lastFeature = Nothing
268     If IsDrawing(index) Then
269         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
271         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
273         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
274         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
275         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
277         loadedDocs.Add model.GetTitle()
    Else
279         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
282     Set doc = app.NewDocument(template, 0, 0#, 0#)
283     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
285     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
287     oldFeatureErrors = doc.ShowFeatureErrorDialog
288     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
290     doc.ShowFeatureErrorDialog = False
291     BuildDesign index
292     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
294         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
296     VerifyEquations
297     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
298     Set fs = CreateObject("Scripting.FileSystemObject")
299     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
300     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
301     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
303     SaveFile fs.BuildPath(folder, native)
304     If IsDrawing(index) Then
305         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
307         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
309         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
311         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
314     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
316         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
318         app.CloseDoc doc.GetTitle()
319         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
321         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
323     status = "ok"
324     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
325     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
328     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
329     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
330     status = "failed"
331     files = "[]"
332     Resume Finished
Finished:
334     On Error GoTo ReportFailed
335     priorRows = resultRows
336     If Len(priorRows) > 0 Then priorRows = priorRows & ","
337     GoSub PersistRow
338     On Error GoTo CleanupFailed
339     EndEntity
340     If status <> "ok" Then
341         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
343         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
345         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
347         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
349         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
351         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
353     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
355         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
357         app.CloseDoc doc.GetTitle()
    End If
359     Set doc = Nothing
360     If Not loadedDocs Is Nothing Then
361         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
363             app.CloseDoc CStr(title)
        Next title
    End If
366     Set loadedDocs = Nothing
367     On Error GoTo ReportFailed
368     GoSub PersistRow
369     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
370     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
373     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
374     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
375     status = "failed"
376     files = "[]"
377     GoSub PersistRow
378     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
381     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
383     elapsed = Timer - started
384     If elapsed < 0 Then elapsed = elapsed + 86400#
385     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
389     resultRows = priorRows & resultRow
390     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
391     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
397     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
398     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
403     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
405     TryTopologySelect = topology.Select4(appendSelection, data)
406     Exit Function
Failed:
408     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
413     If swMajor < 34 And Not always Then Exit Sub
414     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
415     mitigations(itemName) = mitigations(itemName) + 1
416     If primaryFailed Then
417         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
418         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
419         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
425     For Each itemName In mitigations.Keys
426         If Len(entries) > 0 Then entries = entries & " "
427         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
428         If primaryFailures.Exists(itemName) Then
429             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
432     If Len(entries) = 0 Then entries = "none"
433     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
438     For Each itemName In mitigations.Keys
439         If Len(entries) > 0 Then entries = entries & ","
440         counts = "{""count"":" & CStr(mitigations(itemName))
441         If primaryFailures.Exists(itemName) Then
442             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
444         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
446     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
451     channel = FreeFile
452     Open folder & "\FixtureBuilder.log" For Append As #channel
453     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
456     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
461     Set fs = CreateObject("Scripting.FileSystemObject")
462     If Len(tried) > 0 Then tried = tried & "; "
463     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
465     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
472     Set fs = CreateObject("Scripting.FileSystemObject")
473     Select Case kind
        Case "part"
475             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
477             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
479             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
481     If Len(override) > 0 Then
482         candidate = TryTemplate(override, tried)
483         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
486     defaultTemplate = app.GetUserPreferenceStringValue(preference)
487     If Len(defaultTemplate) > 0 Then
488         candidate = TryTemplate(defaultTemplate, tried)
489         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
492     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
494     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
496     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
498     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
500     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
502     extension = fs.GetExtensionName(filename)
503     For Each folder In Split(folders, ";")
504         folder = Trim$(CStr(folder))
505         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
507             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
508             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
510             match = fs.BuildPath(folder, "*." & extension)
511             If Len(tried) > 0 Then tried = tried & "; "
512             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
514             If fs.FolderExists(folder) Then
515                 match = Dir$(match)
516                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
518                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
519                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
520                     match = Dir$()
                Loop
            End If
        End If
    Next folder
525     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
529     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
535     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
536     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
542     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
544     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
546     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
548     Set manager = doc.Extension.CustomPropertyManager("")
549     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
551         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
553         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
556     configs = doc.GetConfigurationNames()
557     If Not IsEmpty(configs) Then
558         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
560             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
561             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
563                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
565                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
573     text = Replace(text, "\", "\\")
574     text = Replace(text, Chr$(34), "\" & Chr$(34))
575     text = Replace(text, vbCr, "\r")
576     text = Replace(text, vbLf, "\n")
577     text = Replace(text, vbTab, "\t")
578     For code = 0 To 31
579         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
581     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
586     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
587     Set regex = CreateObject("VBScript.RegExp")
588     regex.Global = True
589     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
590     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
595     Set stream = CreateObject("ADODB.Stream")
596     stream.Type = 2
597     stream.Charset = "utf-8"
598     stream.Open
599     stream.WriteText text
600     stream.Position = 0
601     stream.Type = 1
602     stream.Position = 3
603     Set binaryStream = CreateObject("ADODB.Stream")
604     binaryStream.Type = 1
605     binaryStream.Open
606     stream.CopyTo binaryStream
607     binaryStream.SaveToFile path, 2
608     binaryStream.Close
609     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
613     If itemName = "last" Then
614         Set Ref = lastFeature
    Else
616         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
621     Require feature, "Feature API returned no feature"
622     Set lastFeature = feature
623     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
625     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
629     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
633     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
639     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
641     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
643     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
646     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
648     If TypeOf entity Is SldWorks.SketchSegment Then
649         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
651         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
653         Set topology = entity
654         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
658             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
659             selected = TryTopologySelect(topology, appendSelection, data)
660             afterSelect = before
661             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
663                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
664                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
665                 If Select4Grew(appendSelection, before, afterSelect) Then
666                     RecordMitigation "select4-false-but-selected", True
667                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
668                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
673             selected = topology.Select4(appendSelection, data)
        End If
675         If Not selected Then
676             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
677             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
679             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
680                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
682             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
690     If appendSelection Then
691         Select4Grew = (after = before + 1)
    Else
693         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
702     If Not appendSelection Then Exit Function
703     RecordMitigation "multiselect2-append-count", True
704     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
705     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
706     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
707     If after <> before + 1 Then Exit Function
708     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
709     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
715     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
716     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
717     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
718     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
725     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
727     bodies = PartDocument(doc).GetBodies2(0, False)
728     If Not IsEmpty(bodies) Then
729         For Each body In bodies
730             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
732                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
735                 entities = body.GetEdges()
            End If
737             If Not IsEmpty(entities) Then
738                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
740                     closeFlag = entity.GetClosestPointOn(x, y, z)
741                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
742                     matches = False
743                     If distance <= 0.0000001 ^ 2 Then
744                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
746                             normal = entity.Normal
747                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
750                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
752                             tangent = curve.Evaluate2(closeFlag(3), 1)
753                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
754                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
757                     If matches Then
758                         count = count + 1
759                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
765     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
771     doc.ClearSelection2 True
772     If Not face Is Nothing Then
773         sketchPlane = "face"
774         Pick face, False, 0
    Else
776         sketchPlane = plane
777         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
779         Set feature = doc.FirstFeature()
780         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
782             If feature.GetTypeName2() = "RefPlane" Then
783                 If count = wanted Then Exit Do
784                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
787             Set feature = feature.GetNextFeature()
        Loop
789         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
791         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
792         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
794             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
795             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
797             doc.ClearSelection2 True
798             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
800             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
804     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
806     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
811     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
813     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
814     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
815     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
817     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
819     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
820     Require active, "Assembly activation failed"
821     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
823     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
824     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
826     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
827     Set components(itemName) = component
828     Ground component, grounded
829     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
834     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
836     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
837     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
839         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
842         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
848     Set assemblyDoc = doc
849     On Error GoTo Failed
850     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
852     Set doc = component.GetModelDoc2()
853     Require doc, "Component model is not loaded"
854     Set entity = Geom(kind, x, y, z, nx, ny, nz)
855     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
857     Set ComponentGeom = component.GetCorrespondingEntity(entity)
858     Require ComponentGeom, "Component entity mapping failed"
859     Exit Function
Failed:
861     message = "(line " & CStr(Erl) & "): " & Err.Description
862     Set doc = assemblyDoc
863     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
869     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
870     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
874         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
876         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
877         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
878         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
879         upper = 0#
880         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
882         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
883         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
886     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
887     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
897     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
899     bodies = PartDocument(doc).GetBodies2(0, False)
900     If Not IsEmpty(bodies) Then
901         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
903             entities = body.GetFaces()
904             If Not IsEmpty(entities) Then
905                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
907                     closeFlag = entity.GetClosestPointOn(x, y, z)
908                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
910                         Set surface = entity.GetSurface()
911                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
913                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
915                                 params = surface.CylinderParams
916                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
917                                 If length > 0 Then
918                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
919                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
920                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
921                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
922                                     If size > 0.000000001 Then
923                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
924                                             count = count + 1
925                                             Set CylinderFace = entity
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
936     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
941     Set assemblyDoc = doc
942     On Error GoTo Failed
943     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
945     Set doc = component.GetModelDoc2()
946     Require doc, "Component model is not loaded"
947     Set entity = CylinderFace(x, y, z, nx, ny, nz)
948     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
950     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
951     Require ComponentCylinderGeom, "Component entity mapping failed"
952     Exit Function
Failed:
954     message = "(line " & CStr(Erl) & "): " & Err.Description
955     Set doc = assemblyDoc
956     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
965     box = component.GetBox(False, False)
966     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
967     If nx <> 0 Then
968         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
970         index = 1: sign = ny: plane = py
    Else
972         index = 2: sign = nz: plane = pz
    End If
974     a = sign * (box(index) - plane)
975     b = sign * (box(index + 3) - plane)
976     low = a: high = b
977     If b < a Then
978         low = b: high = a
    End If
980     centre = (low + high) / 2
981     If wantOutside Then
982         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
984         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
986     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
993     Set surface = entity.GetSurface()
994     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
996     params = surface.CylinderParams
997     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
998     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
1003     For Each item In values
1004         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1010     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1012     For Each key In components.Keys
1013         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1015         map(CStr(key)) = CStr(component.Name2)
    Next key
1017     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1028     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1029         RecordMitigation "showconfiguration-already-active", False, True
1030         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1033     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1035     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1036     If nowActive = configName Then
1037         If Not shown Then
1038             RecordMitigation "showconfiguration-false-but-active", True, True
1039             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1041         Exit Sub
    End If
1043     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1052     Set configManager = doc.ConfigurationManager
1053     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1055     existing = doc.GetConfigurationNames()
1056     If Not IsEmpty(existing) Then
1057         For Each item In existing
1058             If Len(names) > 0 Then names = names & ", "
1059             names = names & CStr(item)
1060             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1064     Set config = configManager.ActiveConfiguration
1065     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1067     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1070     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1071     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1073     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1075     If config.Name <> configName Then
1076         RecordMitigation "configuration-activate-after-add", True, True
1077         ActivateConfiguration doc, configName, "the new configuration"
1078         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1080     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1083         instance = CStr(components(CStr(item)).Name2)
1084         statuses = ""
1085         For attempt = 0 To 1
1086             If attempt = 1 Then
1087                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1089                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1092             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1094             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1095             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1096             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1098             status = component.SetSuppression2(0)
1099             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1100             If status = swSuppressionChangeOk Then
1101                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1102                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1103                 Exit For
            End If
        Next attempt
1106         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1108     wanted = master
1109     If requestedActive <> "master" Then wanted = configName
1110     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1112     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1114     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1115     Set entry = CreateObject("Scripting.Dictionary")
1116     entry("kind") = "configuration"
1117     entry("master") = master
1118     entry("name") = configName
1119     entry("active") = wanted
1120     entry("targets") = targets
1121     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1123     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1131     Set configManager = doc.ConfigurationManager
1132     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1134     Set config = configManager.ActiveConfiguration
1135     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1137     states = config.GetDisplayStates()
1138     If Not IsEmpty(states) Then
1139         For Each item In states
1140             If Len(names) > 0 Then names = names & ", "
1141             names = names & CStr(item)
1142             defaultState = CStr(item)
1143             count = count + 1
        Next item
    End If
1146     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1147     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1149     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1151     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1152     For Each item In targets
1153         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1155         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1157         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1159             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1161             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1163             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1164             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1167     wanted = defaultState
1168     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1170     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1171     Set entry = CreateObject("Scripting.Dictionary")
1172     entry("kind") = "display_state"
1173     entry("default") = defaultState
1174     entry("name") = stateName
1175     entry("active") = wanted
1176     entry("targets") = targets
1177     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1179     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1184     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1186     everyComponent = AssemblyDocument(model).GetComponents(True)
1187     If Not IsEmpty(everyComponent) Then
1188         For Each item In everyComponent
1189             Set component = item
    stepLabel = currentIdentity & ": Name2"
1191             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1194     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1202     existing = model.GetConfigurationNames()
1203     For Each item In existing
1204         If Len(names) > 0 Then names = names & ", "
1205         names = names & CStr(item)
1206         count = count + 1
1207         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1209     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1211     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1213     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1215     active = config.Name
1216     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1217     Set instanceMap = entry("components")
1218     For Each item In existing
1219         ActivateConfiguration model, CStr(item), "saved configuration"
1220         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1222         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1224             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1225             Set component = parts(CStr(instanceMap(label)))
1226             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1228             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1231     ActivateConfiguration model, active, "saved configuration (reactivating)"
1232     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1237     Set parts = SavedComponents(model)
1238     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1240     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1242         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1243         Set component = parts(CStr(instanceMap(label)))
1244         expected = swComponentVisible
1245         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1247         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1255     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1257     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1259     states = config.GetDisplayStates()
1260     For Each item In states
1261         If Len(names) > 0 Then names = names & ", "
1262         names = names & CStr(item)
1263         count = count + 1
1264         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1266     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1268     CheckVisibility model, entry, CStr(entry("active"))
1269     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1271         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1272         CheckVisibility model, entry, CStr(item)
    Next item
1274     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1281     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1282     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1283     Require model, "The saved assembly could not be reopened to read its states back"
1284     On Error GoTo Failed
1285     For Each entry In stateChecks
1286         If Len(report) > 0 Then report = report & "; "
1287         If CStr(entry("kind")) = "configuration" Then
1288             report = report & ReadBackConfiguration(model, entry)
        Else
1290             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1294     app.CloseDoc model.GetTitle()
1295     CheckSavedStates = "saved file read back: " & report
1296     Exit Function
Failed:
1298     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1300     app.CloseDoc model.GetTitle()
1301     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1306     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1308     Set feature = doc.FirstFeature()
1309     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1311         If feature.GetTypeName2() = "RefPlane" Then
1312             If count = wanted Then Exit Do
1313             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1316         Set feature = feature.GetNextFeature()
    Loop
1318     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1320     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1322     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1323     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1325         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1326         Require feature, "Reference plane failed"
1327         Set feature = NewestFeature()
    End If
1329     Require feature, "Reference plane failed"
1330     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1336     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1338     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1340     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1341     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1343     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1345     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1347     doc.ClearSelection2 True
1348     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1350     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1351     Set WorldAxis = NewestFeature()
1352     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1358     Set vertex = edge.GetStartVertex()
1359     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1361     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1363     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1364     For i = 0 To 1
1365         Set vertex = vertices(i)
1366         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1368         point = vertex.GetPoint()
1369         If PointDistance(point, startPoint) <= 0.0000001 Then
1370             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1372             radii(i) = endRadius
        Else
1374             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1377     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1378     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1382     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1388     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1389     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1391     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1396     ReDim result(LBound(values) To UBound(values))
1397     For i = LBound(values) To UBound(values)
1398         result(i) = CDbl(values(i))
    Next i
1400     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1405     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1407     Set point = app.GetMathUtility().CreatePoint(coordinates)
1408     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1410     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1412     Set point = point.MultiplyTransform(sketchTransform)
1413     Require point, "Math point transform failed"
1414     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1417         values = point.ArrayData
1418         RecordMitigation "arraydata-copy-always"
1419         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1420             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1422             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1426         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1437     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1438     matrix = TransformValues(sketchTransform)
1439     If Not MatrixUsable(matrix) Then Exit Function
1440     localValues = MatrixPoint(matrix, x, y, z)
1441     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1442     RecordMitigation "localpoint-arraydata-mismatch"
1443     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1446     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1455     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1456     If planar Then
1457         mapped = PlaneMap(x, y, z)
1458         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1459             RecoverLocalPoint = mapped
1460             Exit Function
        End If
    End If
1463     RecordMitigation "localpoint-zero-detected"
1464     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1465     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1466     If Not matrixLogged Then
1467         If IsArray(matrix) Then
1468             note = note & " matrix=" & NumberList(matrix)
        Else
1470             note = note & " matrix=unavailable"
        End If
1472         matrixLogged = True
    End If
1474     If MatrixUsable(matrix) Then
1475         localValues = MatrixPoint(matrix, x, y, z)
1476         If planar Then
1477             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1478                 RecordMitigation "localpoint-matrix-mismatch"
1479                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1480                 localValues = Empty
            End If
        End If
1483         If IsArray(localValues) Then
1484             RecordMitigation "localpoint-matrix"
1485             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1486             RecoverLocalPoint = localValues
1487             Exit Function
        End If
    End If
1490     If planar Then
1491         RecordMitigation "localpoint-planemap"
1492         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1493         RecoverLocalPoint = mapped
1494         Exit Function
    End If
1496     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1497     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1503     On Error GoTo Failed
1504     TransformValues = sketchTransform.ArrayData
1505     Exit Function
Failed:
1507     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1513     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1523     If Not IsArray(matrix) Then Exit Function
1524     first = LBound(matrix)
1525     If UBound(matrix) - first < 12 Then Exit Function
1526     For i = 0 To 12
1527         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1529     For i = 0 To 2
1530         For j = 0 To 2
1531             dot = 0#
1532             For k = 0 To 2
1533                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1535             expected = 0#
1536             If i = j Then expected = 1#
1537             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1540     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1546     first = LBound(matrix)
1547     scaleFactor = CDbl(matrix(first + 12))
1548     For j = 0 To 2
1549         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1551     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1556     For i = LBound(values) To UBound(values)
1557         If i > LBound(values) Then text = text & ","
1558         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1560     NumberList = text
End Function

Private Sub BeginEntity()
1564     If swMajor < 34 Then Exit Sub
1565     oldAddToDB = doc.SketchManager.AddToDB
1566     entityModeSaved = True
1567     doc.SketchManager.AddToDB = True
1568     RecordMitigation "addtodb-always"
1569     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1573     If Not entityModeSaved Then Exit Sub
1574     doc.SketchManager.AddToDB = oldAddToDB
1575     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1581     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1583     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1585     Set display = doc.AddDimension2(x, y, z)
1586     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1588     Set value = display.GetDimension2(0)
1589     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1591     value.SystemValue = size
1592     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
1599     Set equations = doc.GetEquationMgr()
1600     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
1602     index = equations.Add2(equations.GetCount(), text, True)
1603     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
1609     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
1611     text = """" & target.FullName & """ = " & rightSide
1612     AddEquation text
1613     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
1614     Set drivenDimensions(drivenCount) = target
1615     drivenExpected(drivenCount) = expected
1616     drivenLabels(drivenCount) = label & ": " & text
1617     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
1622     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
1624         measured = drivenDimensions(i).SystemValue
1625         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1633     Set feature = doc.FeatureByPositionReverse(0)
1634     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1636         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1638     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1644     Set feature = doc.FirstFeature()
1645     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1647         If feature.GetTypeName2() = wanted Then
1648             Set FindFeature = feature
1649             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1652         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1658     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1659     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1665     bodies = SolidBodies()
1666     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1668         properties = body.GetMassProperties(1#)
1669         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1671     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1678     direction(axisIndex) = side
1679     bodies = SolidBodies()
1680     first = True
1681     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1683         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1684         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1689         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1690         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1696     measured = MeasuredVolume()
1697     tolerance = 0.0001 * Abs(expected)
1698     If tolerance < 0.05 Then tolerance = 0.05
1699     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1700     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1705     measured = MeasuredExtreme(axisIndex, side)
1706     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1707     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1708     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1713     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1714     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1715     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1720     Set feature = FindFeature("SheetMetal")
1721     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1723     Set sheetData = feature.GetDefinition()
1724     Require sheetData, "Sheet-Metal feature data unavailable"
1725     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1730             Set allowance = sheetData.GetCustomBendAllowance()
1731             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1733             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1735             measured = allowance.KFactor
    End Select
1737     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1738     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1742     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1743     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
1749     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1751         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1752         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1754         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1756         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
1759     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1761     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
1762     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
1772     baseRoute = ""
1773     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
1774     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1775     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1777     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
1778     If Not feature Is Nothing Then
1779         baseRoute = "insert"
1780         Set BaseFlangeFeature = feature
1781         Exit Function
    End If
1783     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
1787     RecordMitigation "baseflange-doc-example", True, True
1788     PrepareBaseFlange profileFeature, kFactor, False
1789     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1791     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
1792     If Not feature Is Nothing Then
1793         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
1795         Set sheet = FindFeature("SheetMetal")
1796         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
1798         Set sheetData = sheet.GetDefinition()
1799         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1801         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
1803         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1805         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
1807         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1809         sheetData.ReleaseSelectionAccess
1810         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
1811         baseRoute = "insert"
1812         Set BaseFlangeFeature = feature
1813         Exit Function
    End If
1815     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
1817     RecordMitigation "baseflange-featuredata", True, True
1818     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1819     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1821     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
1822     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
1824     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
1826     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
1829     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
1831         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
1833         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
1836         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
1839     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
1841     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
1843     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1845     Set feature = doc.FeatureManager.CreateFeature(baseData)
1846     If Not feature Is Nothing Then
1847         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
1848         baseRoute = "featuredata"
1849         Set BaseFlangeFeature = feature
1850         Exit Function
    End If
1852     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
1853     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
1859     Set flange = FindFeature("SMBaseFlange")
1860     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
1862     Set baseFlangeData = flange.GetDefinition()
1863     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1865     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
1866     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
1868         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
1870         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
1873         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
1875         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
1878     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1880     baseFlangeData.ReleaseSelectionAccess
1881     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
1882     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
1887     near = MeasuredExtreme(axisIndex, -side)
1888     far = MeasuredExtreme(axisIndex, side)
1889     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
1890         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
1892         BaseFlangeSide = "wrong"
    Else
1894         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
1899     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
1904     doc.EditUndo2 1
1905     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
1914     Set profileFeature = lastFeature
1915     Require profileFeature, "Base flange profileFeature sketch missing"
1916     origin = planeOffset * 1000#
1917     depth = thickness * 1000#
    ' Step 0: the recipe's side.
1919     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
1920     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1921     If verdict = "other" Then BaseFlangeRefuse near, far, origin
1922     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
1924         RecordMitigation "baseflange-thicken-reverse", True, True
1925         BaseFlangeUndo
1926         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
1927         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1928         If verdict = "ok" Then
1929             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
1931             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
1934             RecordMitigation "baseflange-reverse-direction", True, True
1935             BaseFlangeUndo
1936             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
1937             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1938             If verdict = "ok" Then
1939                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
1941                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
1944                 RecordMitigation "baseflange-modify-reverse", True, True
1945                 BaseFlangeUndo
1946                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
1947                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1948                 For Each member In Array("ReverseThickness", "ReverseDirection")
1949                     If verdict = "ok" Then Exit For
1950                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
1951                     FlipBuiltBaseFlange CStr(member), tried
1952                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1953                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
1954                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
1955                         FlipBuiltBaseFlange CStr(member), tried
1956                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
1959                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
1960                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
1964     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
1965     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
1974     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
1976     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
1977     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
1979     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1981     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
1983     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1985     Set profileSketch = doc.SketchManager.ActiveSketch
1986     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1988     matrix = TransformValues(profileSketch.ModelToSketchTransform)
1989     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
1990     If IsArray(spanStart) Then
1991         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
1992         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
1993         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
1997         doc.ClearSelection2 True
1998         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
2000         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
2002         segments = profileSketch.GetSketchSegments()
2003         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
2004         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
2006         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2008         Set endPoint = profileLine.GetEndPoint2()
2009         Require startPoint, "Converted flange edge has no start point"
2010         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2012         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2014         pb = Array(endPoint.X, endPoint.Y, 0#)
2015         count = 4
    End If
2017     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2018     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2019     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2020     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2021     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2022     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2023     For i = 0 To count - 2
2024         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2025         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2027         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2028         EndEntity
2029         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2032     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2034     doc.SketchManager.InsertSketch True
2035     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2039     Set flangeEdges(0) = edge
2040     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2041     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2049     ReDim edges(count - 1)
2050     ReDim sketches(count - 1)
2051     For i = 0 To count - 1
2052         Set edges(i) = flangeEdges(i)
2053         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2056     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2057     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2058     edgeList = edges
2059     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2061     result = flangeData.AddEdges(edgeList, sketchList)
2062     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2064     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2066     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2068     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2070     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2072     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2074     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2076     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2078     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2080     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2082     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2083     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2085         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2087         flangeData.UseReliefRatio = (reliefMode = 1)
2088         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2090             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2093             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2095             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2099     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2100     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2102     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2103     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2105     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2106     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2107         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2109     Set FlangeFeature = feature
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2119     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2121     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2123     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2124     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2126     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2128     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2129     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2133         RecordMitigation "corner-relief-body-scope", True, True
2134         bodyList = SolidBodies()
2135         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2136         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2138         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2140         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2141         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2142         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2143         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2145         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2146         If reliefError = swCornerReliefError_InvalidBody Then
2147             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2149             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2150             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2152             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2154         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2156     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2157     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2158     For index = LBound(corners) To UBound(corners)
2159         Set cornerItem = corners(index)
2160         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2162             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2164             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2166             cornerItem.SlotWidth = sizeValue
        End If
    Next index
2169     For index = 0 To UBound(corners) - LBound(corners)
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2171         reliefError = cornerData.GetCornerAtIndex(index, holder)
2172         If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2173         Set cornerItem = holder
2174         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": SlotLength"
2176             If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
        End If
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2180     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2181     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2182     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2192     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2194     b = edge.GetEndVertex().GetPoint()
2195     length = PointDistance(a, b)
2196     If kind = "width" Then
2197         If PointDistance(corner, b) < 0.000000001 Then
2198             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2200             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2202         startAt = firstValue: endAt = firstValue + secondValue
    Else
2204         k = 0
2205         For i = 1 To 2
2206             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2208         If b(k) < a(k) Then
2209             swap = a: a = b: b = swap
        End If
2211         startAt = firstValue: endAt = length - secondValue
    End If
2213     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2214     For i = 0 To 2
2215         unit(i) = (b(i) - a(i)) / length
2216         startPoint(i) = a(i) + unit(i) * startAt
2217         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2219     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2226     first = LBound(matrix)
2227     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2228     length = Sqr(du * du + dv * dv)
2229     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2230     nu = -dv / length: nv = du / length
2231     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2232     If component * side < 0 Then
2233         nu = -nu: nv = -nv: component = -component
    End If
2235     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2236     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long) As Object
    ' Point and lengths in metres. A hem folded away from the requested side is
    ' deleted once and rebuilt with Reverse; the side is measured, not assumed.
    Dim feature As Object, attempt As Long, reverseSide As Boolean, before As Double, grew As Boolean, after As Double, measuredText As String
2243     before = MeasuredExtreme(hemAxis, 1)
2244     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2246         doc.ClearSelection2 True
2247         Pick Geom("edge", x, y, z, dx, dy, dz), False, 0
2248         callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap))
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2250         Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2251         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
2252         after = MeasuredExtreme(hemAxis, 1)
2253         If Len(measuredText) > 0 Then measuredText = measuredText & ", "
2254         measuredText = measuredText & "Reverse=" & CStr(reverseSide) & ": " & Replace(Format$(after, "0.0000"), ",", ".") & " mm"
2255         grew = after > before + 0.001
2256         If grew = (hemSide > 0) Then Exit For
2257         If attempt = 1 Then Err.Raise 5, , "Hem folded away from the requested side with both Reverse values (" & callInputs & "); the " & Mid$("XYZ", hemAxis + 1, 1) & "+ extreme of the body was " & Replace(Format$(before, "0.0000"), ",", ".") & " mm before the hem and, after it, " & measuredText & " (a hem toward the requested side must " & IIf(hemSide > 0, "raise", "leave") & " it by more than 0.001 mm)"
2258         RecordMitigation "hem-reverse-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2260         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2262         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side hem selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2264         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the hem folded the wrong way"
2265         reverseSide = True
    Next attempt
2267     If reverseSide Then fallbackSuccesses("hem-reverse-retry") = fallbackSuccesses("hem-reverse-retry") + 1
    stepLabel = currentIdentity & ": GetTypeName2"
2269     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2270     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2275     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2276     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2277         RecordMitigation "hem-edge-at-flange-top", False, True
2278         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2283     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2293     matrix = view.ModelToViewTransform.ArrayData
2294     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2295     first = LBound(matrix)
2296     For i = 0 To 5
2297         ones = 0
2298         zeros = 0
2299         For j = 0 To 2
2300             If i < 3 Then
2301                 value = CDbl(matrix(first + 3 * i + j))
            Else
2303                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2305             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2306             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2308         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2310     For i = 0 To 2
2311         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2318     first = LBound(matrix)
2319     For j = 0 To 2
2320         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2322     For i = 0 To 2
2323         For j = 0 To 2
2324             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2327     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2331     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2339     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2344     For i = 0 To 2
2345         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2347     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2353     stored = record(key)
2354     If convert = 0 Then
2355         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2357         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2368     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2370     matrix = view.ModelToViewTransform.ArrayData
2371     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2373     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2374     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2375     Set found = New Collection
2376     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2378         Set curve = entity.GetCurve()
2379         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2381             If curve.IsLine() Then
2382                 Set record = CreateObject("Scripting.Dictionary")
2383                 record("kind") = "line"
2384                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2386                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2388                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2390                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2393                 parameters = curve.CircleParams
2394                 Set record = CreateObject("Scripting.Dictionary")
2395                 record("kind") = "circle"
2396                 Set record("entity") = entity
2397                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2399                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2404     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2405     chosen = -1
2406     For convert = 0 To 1
2407         ok = True
2408         For Each record In found
2409             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2410             If record("kind") = "line" Then
2411                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2414         If ok Then
2415             chosen = convert
2416             Exit For
        End If
    Next convert
2419     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2420     spaceName = IIf(chosen = 0, "model", "view")
2421     For Each record In found
2422         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2423         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2425     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2431     For Each record In records
2432         If record("kind") = "line" Then
2433             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2434                 Set PlanSingle = record
2435                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2444     For Each record In records
2445         If record("kind") = "circle" Then
2446             If NearFlat(record("a"), point) Then
2447                 Set PlanReference = record
2448                 Exit Function
            End If
        End If
    Next record
2452     For Each record In records
2453         If record("kind") = "line" Then
2454             a = record("a")
2455             b = record("b")
2456             runX = b(0) - a(0)
2457             runY = b(1) - a(1)
2458             size = Sqr(runX * runX + runY * runY)
2459             If size > 0.000000001 Then
2460                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2461                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2462                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2463                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2464                         Set PlanReference = record
2465                         Exit Function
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
2477     dx = second(0) - first(0)
2478     dy = second(1) - first(1)
2479     length = Sqr(dx * dx + dy * dy)
2480     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2481     Set lineRecord = PlanSingle(records, first, second)
2482     If Not lineRecord Is Nothing Then
2483         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2485         DimensionPlan.Add lineRecord
2486         Exit Function
    End If
2488     Set one = PlanReference(records, first, dx / length, dy / length)
2489     Set two = PlanReference(records, second, dx / length, dy / length)
2490     If one Is Nothing Or two Is Nothing Then Exit Function
2491     If one Is two Then Exit Function
2492     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2494     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2496     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2500     On Error GoTo Failed
2501     Pick entity, appendSelection, 0
2502     TryPick = True
2503     Exit Function
Failed:
2505     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2512     doc.ClearSelection2 True
2513     If source Is Nothing Then
2514         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2516         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2519         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2521         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2523         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2525     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2527     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2529     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2530         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2532         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2534         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2536         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2537         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2539     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2545     For Each record In plan
2546         If Len(kinds) > 0 Then kinds = kinds & "+"
2547         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2550     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2552     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2554     doc.ClearSelection2 True
2555     Set pickView = view
2556     i = 0
2557     For Each record In plan
2558         If Not TryPick(record("entity"), i > 0) Then
2559             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2561             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2562             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2564         i = i + 1
    Next record
2566     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2568     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
2570     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
2572     Set display = doc.AddDimension2(textX, textY, 0#)
2573     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
2575     Set dimensionValue = display.GetDimension2(0)
2576     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
2578     measured = dimensionValue.SystemValue / 0.001
2579     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2581     doc.ClearSelection2 True
2582     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2588     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
2590     Set view = drawingInterface.GetFirstView()
2591     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
2593         Set display = view.GetFirstDisplayDimension5()
2594         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
2596             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2597             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
2599             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
2601             If seen.Exists(key) Then
2602                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
2605                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
2608             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
2611         Set view = view.GetNextView()
    Loop
2613     For i = LBound(expected) To UBound(expected)
2614         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
2616         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2617         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
2619             seen.Remove key
        Else
2621             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
2625     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2626     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
2637     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
2639     Set sheetObject = drawingInterface.GetCurrentSheet()
2640     Require sheetObject, "The new drawing has no current sheet"
2641     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
2643     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
2644     labels = Array("base", "vertical", "beside")
2645     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
2646     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
2647     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
2648     For k = 0 To 2
2649         Set activeView = views(k)
2650         axes(k) = ViewDrop(activeView)
2651         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
2653         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
2655     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
2656     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
2657     ReDim expected(UBound(dims))
2658     For index = 0 To UBound(dims)
2659         dimensionItem = dims(index)
2660         expected(index) = CDbl(dimensionItem(0))
2661         chosenView = -1
2662         For k = 0 To 2
2663             If Not cacheDone(k) Then
2664                 Set activeView = views(k)
2665                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
2666                 cacheDone(k) = True
            End If
2668             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
2669             If Not plan Is Nothing Then
2670                 chosenView = k
2671                 Exit For
            End If
        Next k
2674         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
2675         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
2677         outline = activeView.GetOutline()
2678         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
2679         text = ""
    stepLabel = currentIdentity & ": Count"
2681         For k = 0 To plan.Count - 1
2682             If k > 0 Then text = text & " + "
2683             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
2686         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
2688     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2695     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2697     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2698     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2700     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2701     If Err.Number = 0 Then SaveFile path
2702     failureNumber = Err.Number
2703     failure = Err.Description
2704     failingStep = stepLabel
2705     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2707     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2708     stepLabel = failingStep
2709     On Error GoTo 0
2710     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2711     stepLabel = currentIdentity & ": DXF file check"
2712     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
2714     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
2716     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
2718     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
2723     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
2724     Set BreakCornerFeature = NewestFeature()
2725     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2727     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
2733     Set FoldedFlatPattern = FindFeature("FlatPattern")
2734     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
2736     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
2737     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
2738     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
2750     along = distance: across = distance * Tan(angle)
2751     If wantFlipped Then
2752         wanted = across: other = along
    Else
2754         wanted = along: other = across
    End If
2756     flipBit = wantFlipped
2757     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2759         doc.ClearSelection2 True
2760         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
2761         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2763         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
2764         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
2765         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
2767         closeFlag = face.GetClosestPointOn(ex, ey, ez)
2768         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
2769         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
2770         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
2771         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2773         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2775         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2777         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
2778         flipBit = Not flipBit
    Next attempt
2780     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
2781     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
2788     RecordMitigation "fillet3-variable-doc-example", True, True
2789     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2791     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
2793         doc.ClearSelection2 True
2794         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
2797     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
2798     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
2809     RecordMitigation "fillet-variable-featuredata", True, True
2810     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
2811     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
2812     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
2814     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2816     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
2817     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
2819     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
2820     Set edgeArray(0) = edge
2821     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
2823     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
2825     count = filletData.FilletItemsCount
2826     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
2828         RecordMitigation "fillet-variable-access-selections", True, True
2829         firstCount = count
2830         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
2831         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
2833         accessed = filletData.AccessSelections(doc, Nothing)
2834         failureNumber = Err.Number
2835         failure = Err.Description
2836         Err.Clear
2837         On Error GoTo 0
2838         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
2842             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
2843             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
2845         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
2847         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
2849         count = filletData.FilletItemsCount
2850         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2852             If accessed Then filletData.ReleaseSelectionAccess
2853             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
2855         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
2858     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
2860     Set ends(1) = edge.GetEndVertex()
2861     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
2863         Set filletItem = filletData.GetFilletItemAtIndex(index)
2864         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
2865         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
2867         point = filletItem.GetPoint()
2868         failure = Err.Description
2869         If Err.Number <> 0 Then point = Empty
2870         Err.Clear
2871         On Error GoTo 0
2872         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
2873         matched = -1
2874         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
2876             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
2878         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
2879         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
2880         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
2882         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2885     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2887     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
2888     If VariableFilletFeatureData Is Nothing Then
2889         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
2891         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function YesNo(ByVal value As Boolean) As String
2896     If value Then
2897         YesNo = "True"
    Else
2899         YesNo = "False"
    End If
End Function

Private Sub SelectFeature(ByVal target As Object, ByVal appendSelection As Boolean, ByVal mark As Long, ByVal label As String, ByVal byNameType As String)
    ' Round 9: confirm a tree feature's selection by the selection count, not by Select2's return value; the fallback
    ' selects it by name and type (a helix is REFERENCECURVES) with SelectByID2.
    Dim before As Long, after As Long, selected As Boolean
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2908     If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2910     selected = target.Select2(appendSelection, mark)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2912     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
2913     If selected Or after = before + 1 Then
2914         If Not selected Then
2915             RecordMitigation "feature-select2-false-but-selected", True, True
2916             fallbackSuccesses("feature-select2-false-but-selected") = fallbackSuccesses("feature-select2-false-but-selected") + 1
        End If
2918         Exit Sub
    End If
2920     If Len(byNameType) > 0 Then
2921         RecordMitigation "feature-select-by-name", True, True
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2923         doc.Extension.SelectByID2 target.Name, byNameType, 0#, 0#, 0#, appendSelection, mark, Nothing, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2925         If doc.SelectionManager.GetSelectedObjectCount2(-1) = before + 1 Then
2926             fallbackSuccesses("feature-select-by-name") = fallbackSuccesses("feature-select-by-name") + 1
2927             Exit Sub
        End If
    End If
2930     Err.Raise 5, , label & " selection failed" & SelectionSummary()
End Sub

Private Sub SelectStartPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    ' The helix start as the second selection: SelectByID2 at its coordinates, by the first point type that selects.
    Dim kinds As Variant, i As Long, before As Long, grew As Long, returned As Boolean, tried As String
2936     kinds = Array("VERTEX", "POINT", "EXTSKETCHPOINT")
2937     For i = 0 To UBound(kinds)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2939         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2941         returned = doc.Extension.SelectByID2("", CStr(kinds(i)), x, y, z, True, 1, Nothing, 0)
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2943         grew = doc.SelectionManager.GetSelectedObjectCount2(-1) - before
2944         tried = tried & CStr(kinds(i)) & " returned " & YesNo(returned) & ", selected " & CStr(grew) & "; "
2945         If grew = 1 Then
2946             If i > 0 Then
2947                 RecordMitigation "start-point-select-type", True, True
2948                 fallbackSuccesses("start-point-select-type") = fallbackSuccesses("start-point-select-type") + 1
            End If
2950             Exit Sub
        End If
    Next i
2953     Err.Raise 5, , "The helix start point could not be selected at (" & NumberList(Array(x * 1000#, y * 1000#, z * 1000#)) & ") mm (" & tried & ")" & SelectionSummary()
End Sub

Private Function NewFeatureAfter(ByVal beforeName As String, ByVal apiName As String, ByVal wanted As String, ByVal candidate As Object, ByVal detail As String) As Object
    ' The feature an API call just created, or an explicit failure when it created none of the wanted kind.
    Dim made As Object, typeName As String, found As Boolean, piece As Variant, shown As String
2959     If candidate Is Nothing Then
2960         Set made = NewestFeature()
    Else
2962         Set made = candidate
    End If
2964     If made Is Nothing Then Err.Raise 5, , apiName & " created no " & wanted & " feature (the part has no features)"
    stepLabel = currentIdentity & ": GetTypeName2"
2966     typeName = made.GetTypeName2()
    stepLabel = currentIdentity & ": Name"
2968     shown = made.Name
2969     For Each piece In Split(LCase$(wanted), "|")
2970         If InStr(1, LCase$(typeName), CStr(piece), vbBinaryCompare) > 0 Then found = True
    Next piece
2972     If shown = beforeName Or Not found Then
2973         stepLabel = currentIdentity & ": " & apiName
2974         Err.Raise 5, , apiName & " created no " & Replace(wanted, "|", " or ") & " feature (the newest feature is " & typeName & " '" & shown & "')" & detail & SelectionSummary()
    End If
2976     Set NewFeatureAfter = made
End Function

Private Function NewestName() As String
    Dim made As Object
2981     Set made = NewestFeature()
    stepLabel = currentIdentity & ": Name"
2983     If Not made Is Nothing Then NewestName = made.Name
End Function

Private Sub NoteFalseCall(ByVal callName As String, ByVal returned As Boolean)
2987     If returned Then Exit Sub
2988     RecordMitigation "variable-helix-call-returned-false", False, True
2989     AppendLog currentFolder, currentIdentity, "helix", 0, 0, callName & " returned False; continuing, the helix feature and its read-back decide"
End Sub

Private Sub HelixReadBack(ByVal helix As Object, ByVal expected As Variant, ByVal label As String, ByVal wantVariable As Boolean)
    ' Log the definition SolidWorks shows (Height, Pitch, Revolution ...), then fail if it differs from the recipe.
    ' expected = Array(height m, pitch m, revolutions); -1 means not checked.
    Dim helixData As Object, text As String, problems As String, pitchCount As String, variableFlag As Boolean
    stepLabel = currentIdentity & ": GetDefinition"
2997     Set helixData = helix.GetDefinition()
2998     If helixData Is Nothing Then
2999         AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, label & ": the helix definition is unavailable (IFeature.GetDefinition returned nothing)"
3000         Exit Sub
    End If
3002     pitchCount = "n/a"
3003     If wantVariable Then
3004         pitchCount = "unreadable"
3005         On Error Resume Next
    stepLabel = currentIdentity & ": PitchCount"
3007         pitchCount = CStr(helixData.PitchCount)
3008         If Err.Number <> 0 Then pitchCount = "unreadable"
3009         Err.Clear
3010         On Error GoTo 0
    End If
    stepLabel = currentIdentity & ": VariablePitch"
3013     variableFlag = helixData.VariablePitch
    stepLabel = currentIdentity & ": DefinedBy"
3015     text = label & ": DefinedBy=" & CStr(helixData.DefinedBy) & " Height=" & NumberList(Array(helixData.Height * 1000#)) & " mm Pitch=" & NumberList(Array(helixData.Pitch * 1000#)) & _
        " mm Revolution=" & NumberList(Array(helixData.Revolution)) & " StartingAngle=" & NumberList(Array(helixData.StartingAngle * 180# / 3.14159265358979)) & _
        " deg Clockwise=" & YesNo(helixData.Clockwise) & " ReverseDirection=" & YesNo(helixData.ReverseDirection) & " Taper=" & YesNo(helixData.Taper) & _
        " TaperAngle=" & NumberList(Array(helixData.TaperAngle * 180# / 3.14159265358979)) & " deg TaperOutward=" & YesNo(helixData.TaperOutward) & _
        " VariablePitch=" & YesNo(variableFlag) & " PitchCount=" & pitchCount
3020     AppendLog currentFolder, currentIdentity, "helix read-back", 0, 0, text
3021     If expected(0) >= 0# Then
    stepLabel = currentIdentity & ": Height"
3023         If Abs(helixData.Height - expected(0)) > 0.000000001 Then problems = problems & "; Height " & NumberList(Array(helixData.Height * 1000#)) & ", expected " & NumberList(Array(expected(0) * 1000#))
    End If
3025     If expected(1) >= 0# Then
    stepLabel = currentIdentity & ": Pitch"
3027         If Abs(helixData.Pitch - expected(1)) > 0.000000001 Then problems = problems & "; Pitch " & NumberList(Array(helixData.Pitch * 1000#)) & ", expected " & NumberList(Array(expected(1) * 1000#))
    End If
3029     If expected(2) >= 0# Then
    stepLabel = currentIdentity & ": Revolution"
3031         If Abs(helixData.Revolution - expected(2)) > 0.000001 Then problems = problems & "; Revolution " & NumberList(Array(helixData.Revolution)) & ", expected " & NumberList(Array(expected(2)))
    End If
3033     If wantVariable And Not variableFlag Then problems = problems & "; VariablePitch False, expected a variable-pitch helix"
3034     If Len(problems) > 0 Then Err.Raise 5, , "The " & label & " SolidWorks built differs from the recipe:" & Mid$(problems, 2) & " (" & text & ")"
End Sub

Private Function BuildHelix(ByVal sketchFeature As Object, ByVal defined As Long, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal tapered As Boolean, ByVal outward As Boolean, ByVal height As Double, ByVal pitch As Double, ByVal revolutions As Double, ByVal taper As Double, ByVal startAngle As Double, ByVal expected As Variant, ByVal label As String) As Object
    ' IModelDoc2.InsertHelix (a Sub; metres and radians) with the circle sketch selected; then find the new feature.
    Dim beforeName As String, made As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3041     doc.ClearSelection2 True
3042     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3043     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertHelix"
3045     doc.InsertHelix reverse, clockwise, tapered, outward, defined, height, pitch, revolutions, taper, startAngle
3046     Set made = NewFeatureAfter(beforeName, "InsertHelix", "helix|spiral", Nothing, "")
3047     HelixReadBack made, expected, label, False
3048     Set BuildHelix = made
End Function

Private Function BuildVariableHelix(ByVal sketchFeature As Object, ByVal reverse As Boolean, ByVal clockwise As Boolean, ByVal startAngle As Double, ByVal regions As Variant, ByVal label As String) As Object
    ' regions = Array(revolutions, pitch, diameter, ...) per region, metres. Defined by pitch and revolution; every later
    ' region's Height argument carries its cumulative revolutions.
    Dim beforeName As String, candidate As Object, made As Object, i As Long
    stepLabel = currentIdentity & ": ClearSelection2"
3056     doc.ClearSelection2 True
3057     SelectFeature sketchFeature, False, 0, "Helix sketch", ""
3058     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertVariablePitchHelix"
3060     NoteFalseCall "InsertVariablePitchHelix", doc.FeatureManager.InsertVariablePitchHelix(reverse, clockwise, swHelixDefinedBy_PitchAndRevolution, startAngle)
    stepLabel = currentIdentity & ": AddVariablePitchHelixFirstPitchAndDiameter"
3062     NoteFalseCall "AddVariablePitchHelixFirstPitchAndDiameter", doc.FeatureManager.AddVariablePitchHelixFirstPitchAndDiameter(regions(1), regions(2))
3063     For i = 1 To (UBound(regions) + 1) \ 3 - 1
    stepLabel = currentIdentity & ": AddVariablePitchHelixSegment"
3065         NoteFalseCall "AddVariablePitchHelixSegment", doc.FeatureManager.AddVariablePitchHelixSegment(regions(3 * i), regions(3 * i + 2), regions(3 * i + 1))
    Next i
    stepLabel = currentIdentity & ": EndVariablePitchHelix"
3068     Set candidate = doc.FeatureManager.EndVariablePitchHelix()
3069     Set made = NewFeatureAfter(beforeName, "EndVariablePitchHelix", "helix|spiral", candidate, "")
3070     HelixReadBack made, Array(-1#, -1#, -1#), label, True
3071     Set BuildVariableHelix = made
End Function

Private Function PlaneNormalToCurve(ByVal curveFeature As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    ' A reference plane perpendicular to the curve (mark 0) and coincident with its start point (mark 1).
    Dim beforeName As String, made As Object, summary As String
    stepLabel = currentIdentity & ": ClearSelection2"
3078     doc.ClearSelection2 True
3079     SelectFeature curveFeature, False, 0, "Helix (curve for the plane)", "REFERENCECURVES"
3080     SelectStartPoint x, y, z
3081     summary = SelectionSummary()
3082     beforeName = NewestName()
    stepLabel = currentIdentity & ": InsertRefPlane"
3084     Set made = doc.FeatureManager.InsertRefPlane(swRefPlaneReferenceConstraint_Perpendicular, 0#, swRefPlaneReferenceConstraint_Coincident, 0#, 0, 0#)
3085     Set made = NewFeatureAfter(beforeName, "InsertRefPlane", "RefPlane", Nothing, " (perpendicular to the helix, coincident with its start; before the call)" & summary)
3086     Set PlaneNormalToCurve = made
End Function

Private Sub StartSketchOnFeature(ByVal planeFeature As Object)
    ' A sketch on a plane that is not a principal plane (the plane normal to a helix).
    stepLabel = currentIdentity & ": ClearSelection2"
3092     doc.ClearSelection2 True
3093     sketchPlane = "on_plane"
3094     Require planeFeature, "Profile plane was not built"
3095     SelectFeature planeFeature, False, 0, "Profile plane", ""
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3097     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
3099     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Sub ProfileCentre(ByRef p As Variant)
    ' The circle centre in the tilted profile plane must lie in that plane (sketch z = 0); log where it is.
3104     AppendLog currentFolder, currentIdentity, "profile circle", 0, 0, "centre in the profile plane sketch (m) = " & NumberList(Array(CDbl(p(0)), CDbl(p(1)), CDbl(p(2))))
3105     If Abs(CDbl(p(2))) > 0.000001 Then Err.Raise 5, , "The profile plane does not contain the helix start: its sketch z is " & NumberList(Array(CDbl(p(2)))) & " m at the circle centre"
3106     p(2) = 0#
End Sub

Private Sub PierceCircle(ByVal circleSegment As Object, ByVal curveFeature As Object)
    ' A Pierce relation between the circle centre and the helix. The centre is already at the helix start (plane
    ' transform), so a relation that cannot be added is logged and skipped, never fatal.
    Dim centrePoint As Object, selectData As Object, held As Long, reason As String
3113     On Error GoTo Skipped
    stepLabel = currentIdentity & ": ClearSelection2"
3115     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetCenterPoint2"
3117     Set centrePoint = circleSegment.GetCenterPoint2()
3118     If centrePoint Is Nothing Then Err.Raise 5, , "The circle centre point is unavailable"
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3120     Set selectData = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3122     selectData.Mark = 0
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3124     centrePoint.Select4 False, selectData
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3126     curveFeature.Select2 True, 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
3128     held = doc.SelectionManager.GetSelectedObjectCount2(-1)
3129     If held <> 2 Then Err.Raise 5, , "The selection holds " & CStr(held) & " entities, expected the centre and the helix"
    stepLabel = currentIdentity & ": SketchAddConstraints"
3131     doc.SketchAddConstraints "sgATPIERCE"
3132     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation added between the circle centre and the helix"
3133     On Error Resume Next
    stepLabel = currentIdentity & ": ClearSelection2"
3135     doc.ClearSelection2 True
3136     Exit Sub
Skipped:
3138     reason = Err.Description
3139     On Error Resume Next
3140     RecordMitigation "pierce-relation-skipped", True, True
3141     fallbackSuccesses("pierce-relation-skipped") = fallbackSuccesses("pierce-relation-skipped") + 1
3142     AppendLog currentFolder, currentIdentity, "pierce", 0, 0, "Pierce relation not added (" & reason & "); the centre stays where the plane transform put it, on the helix start"
    stepLabel = currentIdentity & ": ClearSelection2"
3144     doc.ClearSelection2 True
End Sub

Private Function DesignId(ByVal index As Long) As String
3148     Select Case index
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
3260     Select Case index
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
3372     Select Case index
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
3384     Select Case index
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
3496     checkFailures = ""
3497     checkReport = ""
3498     Select Case index
        Case 0
3500             ExpectVolume 6000.0#
3501             ExpectBound 0, -1, -10.0#
3502             ExpectBound 1, -1, -15.0#
3503             ExpectBound 2, -1, 0.0#
3504             ExpectBound 0, 1, 10.0#
3505             ExpectBound 1, 1, 15.0#
3506             ExpectBound 2, 1, 10.0#
        Case 1
3508             ExpectVolume 7200.0#
3509             ExpectBound 0, -1, -10.0#
3510             ExpectBound 1, -1, -15.0#
3511             ExpectBound 2, -1, 0.0#
3512             ExpectBound 0, 1, 10.0#
3513             ExpectBound 1, 1, 15.0#
3514             ExpectBound 2, 1, 12.0#
        Case 2
3516             ExpectVolume 62831.85#
3517             ExpectBound 0, -1, -30.0#
3518             ExpectBound 1, -1, -30.0#
3519             ExpectBound 2, -1, 0.0#
3520             ExpectBound 0, 1, 30.0#
3521             ExpectBound 1, 1, 30.0#
3522             ExpectBound 2, 1, 40.0#
        Case 3
3524             ExpectVolume 47123.89#
3525             ExpectBound 2, -1, 0.0#
3526             ExpectBound 2, 1, 40.0#
        Case 4
3528             ExpectVolume 5803.65#
3529             ExpectBound 0, -1, -10.0#
3530             ExpectBound 1, -1, -15.0#
3531             ExpectBound 2, -1, 0.0#
3532             ExpectBound 0, 1, 10.0#
3533             ExpectBound 1, 1, 15.0#
3534             ExpectBound 2, 1, 10.0#
        Case 5
3536             ExpectVolume 5671.7#
3537             ExpectBound 0, -1, -10.0#
3538             ExpectBound 1, -1, -15.0#
3539             ExpectBound 2, -1, 0.0#
3540             ExpectBound 0, 1, 10.0#
3541             ExpectBound 1, 1, 15.0#
3542             ExpectBound 2, 1, 10.0#
        Case 6
3544             ExpectVolume 5991.42#
3545             ExpectBound 0, -1, -10.0#
3546             ExpectBound 1, -1, -15.0#
3547             ExpectBound 2, -1, 0.0#
3548             ExpectBound 0, 1, 10.0#
3549             ExpectBound 1, 1, 15.0#
3550             ExpectBound 2, 1, 10.0#
        Case 7
3552             ExpectVolume 5980.69#
3553             ExpectBound 0, -1, -10.0#
3554             ExpectBound 1, -1, -15.0#
3555             ExpectBound 2, -1, 0.0#
3556             ExpectBound 0, 1, 10.0#
3557             ExpectBound 1, 1, 15.0#
3558             ExpectBound 2, 1, 10.0#
        Case 8
3560             ExpectVolume 5982.83#
3561             ExpectBound 0, -1, -10.0#
3562             ExpectBound 1, -1, -15.0#
3563             ExpectBound 2, -1, 0.0#
3564             ExpectBound 0, 1, 10.0#
3565             ExpectBound 1, 1, 15.0#
3566             ExpectBound 2, 1, 10.0#
        Case 9
3568             ExpectBound 0, -1, -10.0#
3569             ExpectBound 1, -1, -15.0#
3570             ExpectBound 2, -1, 0.0#
3571             ExpectBound 0, 1, 10.0#
3572             ExpectBound 1, 1, 15.0#
3573             ExpectBound 2, 1, 10.0#
        Case 10
3575             ExpectBound 0, -1, -10.0#
3576             ExpectBound 1, -1, -15.0#
3577             ExpectBound 2, -1, 0.0#
3578             ExpectBound 0, 1, 10.0#
3579             ExpectBound 1, 1, 15.0#
3580             ExpectBound 2, 1, 10.0#
        Case 11
3582             ExpectVolume 5990.0#
3583             ExpectBound 0, -1, -10.0#
3584             ExpectBound 1, -1, -15.0#
3585             ExpectBound 2, -1, 0.0#
3586             ExpectBound 0, 1, 10.0#
3587             ExpectBound 1, 1, 15.0#
3588             ExpectBound 2, 1, 10.0#
        Case 12
3590             ExpectVolume 5977.5#
3591             ExpectBound 0, -1, -10.0#
3592             ExpectBound 1, -1, -15.0#
3593             ExpectBound 2, -1, 0.0#
3594             ExpectBound 0, 1, 10.0#
3595             ExpectBound 1, 1, 15.0#
3596             ExpectBound 2, 1, 10.0#
        Case 13
3598             ExpectVolume 5980.0#
3599             ExpectBound 0, -1, -10.0#
3600             ExpectBound 1, -1, -15.0#
3601             ExpectBound 2, -1, 0.0#
3602             ExpectBound 0, 1, 10.0#
3603             ExpectBound 1, 1, 15.0#
3604             ExpectBound 2, 1, 10.0#
        Case 14
3606             ExpectVolume 5980.0#
3607             ExpectBound 0, -1, -10.0#
3608             ExpectBound 1, -1, -15.0#
3609             ExpectBound 2, -1, 0.0#
3610             ExpectBound 0, 1, 10.0#
3611             ExpectBound 1, 1, 15.0#
3612             ExpectBound 2, 1, 10.0#
        Case 15
3614             ExpectVolume 5976.91#
3615             ExpectBound 0, -1, -10.0#
3616             ExpectBound 1, -1, -15.0#
3617             ExpectBound 2, -1, 0.0#
3618             ExpectBound 0, 1, 10.0#
3619             ExpectBound 1, 1, 15.0#
3620             ExpectBound 2, 1, 10.0#
        Case 16
3622             ExpectVolume 5976.91#
3623             ExpectBound 0, -1, -10.0#
3624             ExpectBound 1, -1, -15.0#
3625             ExpectBound 2, -1, 0.0#
3626             ExpectBound 0, 1, 10.0#
3627             ExpectBound 1, 1, 15.0#
3628             ExpectBound 2, 1, 10.0#
        Case 17
3630             ExpectVolume 2098.5#
3631             ExpectBound 0, -1, -10.0#
3632             ExpectBound 1, -1, -15.0#
3633             ExpectBound 2, -1, 0.0#
3634             ExpectBound 0, 1, 10.0#
3635             ExpectBound 1, 1, 15.0#
3636             ExpectBound 2, 1, 10.0#
        Case 18
3638             ExpectVolume 2672.0#
3639             ExpectBound 0, -1, -10.0#
3640             ExpectBound 1, -1, -15.0#
3641             ExpectBound 2, -1, 0.0#
3642             ExpectBound 0, 1, 10.0#
3643             ExpectBound 1, 1, 15.0#
3644             ExpectBound 2, 1, 10.0#
        Case 19
3646             ExpectVolume 11623.01#
3647             ExpectBound 0, -1, 0.0#
3648             ExpectBound 1, -1, 0.0#
3649             ExpectBound 2, -1, 0.0#
3650             ExpectBound 0, 1, 60.0#
3651             ExpectBound 1, 1, 40.0#
3652             ExpectBound 2, 1, 5.0#
        Case 20
3654             ExpectVolume 11497.35#
3655             ExpectBound 0, -1, 0.0#
3656             ExpectBound 1, -1, 0.0#
3657             ExpectBound 2, -1, 0.0#
3658             ExpectBound 0, 1, 60.0#
3659             ExpectBound 1, 1, 40.0#
3660             ExpectBound 2, 1, 5.0#
        Case 21
3662             ExpectVolume 13288.94#
3663             ExpectBound 0, -1, -30.0#
3664             ExpectBound 1, -1, -30.0#
3665             ExpectBound 2, -1, 0.0#
3666             ExpectBound 0, 1, 30.0#
3667             ExpectBound 1, 1, 30.0#
3668             ExpectBound 2, 1, 5.0#
        Case 22
3670             ExpectVolume 13006.19#
3671             ExpectBound 0, -1, -30.0#
3672             ExpectBound 1, -1, -30.0#
3673             ExpectBound 2, -1, 0.0#
3674             ExpectBound 0, 1, 30.0#
3675             ExpectBound 1, 1, 30.0#
3676             ExpectBound 2, 1, 5.0#
        Case 23
3678             ExpectVolume 6250.0#
3679             ExpectBound 0, -1, -10.0#
3680             ExpectBound 1, -1, -20.0#
3681             ExpectBound 2, -1, 0.0#
3682             ExpectBound 0, 1, 10.0#
3683             ExpectBound 1, 1, 20.0#
3684             ExpectBound 2, 1, 10.0#
        Case 24
3686             ExpectVolume 6300.0#
3687             ExpectBound 0, -1, -10.0#
3688             ExpectBound 1, -1, -20.0#
3689             ExpectBound 2, -1, 0.0#
3690             ExpectBound 0, 1, 10.0#
3691             ExpectBound 1, 1, 20.0#
3692             ExpectBound 2, 1, 10.0#
        Case 25
3694             ExpectVolume 825.71#
        Case 26
3696             ExpectVolume 1290.17#
        Case 27
3698             ExpectBound 0, -1, -10.0#
3699             ExpectBound 1, -1, -10.0#
3700             ExpectBound 2, -1, 0.0#
3701             ExpectBound 0, 1, 10.0#
3702             ExpectBound 1, 1, 10.0#
3703             ExpectBound 2, 1, 30.0#
        Case 28
3705             ExpectBound 0, -1, -10.0#
3706             ExpectBound 1, -1, -10.0#
3707             ExpectBound 2, -1, 0.0#
3708             ExpectBound 0, 1, 10.0#
3709             ExpectBound 1, 1, 10.0#
3710             ExpectBound 2, 1, 40.0#
        Case 29
3712             ExpectVolume 6000.0#
3713             ExpectSize 0, 20.0#
3714             ExpectSize 1, 30.0#
3715             ExpectSize 2, 10.0#
        Case 30
3717             ExpectVolume 9375.0#
3718             ExpectSize 0, 25.0#
3719             ExpectSize 1, 30.0#
3720             ExpectSize 2, 12.5#
        Case 31
3722             ExpectVolume 392.7#
3723             ExpectBound 0, -1, -5.0#
3724             ExpectBound 1, -1, -5.0#
3725             ExpectBound 2, -1, 15.0#
3726             ExpectBound 0, 1, 5.0#
3727             ExpectBound 1, 1, 5.0#
3728             ExpectBound 2, 1, 20.0#
        Case 32
3730             ExpectVolume 392.7#
3731             ExpectBound 0, -1, -5.0#
3732             ExpectBound 1, -1, -5.0#
3733             ExpectBound 2, -1, 20.0#
3734             ExpectBound 0, 1, 5.0#
3735             ExpectBound 1, 1, 5.0#
3736             ExpectBound 2, 1, 25.0#
        Case 33
3738             ExpectVolume 299.43#
        Case 34
3740             ExpectVolume 318.09#
        Case 35
3742             ExpectVolume 6000.0#
3743             ExpectBound 0, -1, -10.0#
3744             ExpectBound 1, -1, -15.0#
3745             ExpectBound 2, -1, 0.0#
3746             ExpectBound 0, 1, 10.0#
3747             ExpectBound 1, 1, 15.0#
3748             ExpectBound 2, 1, 10.0#
        Case 36
3750             ExpectVolume 6000.0#
3751             ExpectBound 0, -1, -10.0#
3752             ExpectBound 1, -1, -15.0#
3753             ExpectBound 2, -1, 0.0#
3754             ExpectBound 0, 1, 10.0#
3755             ExpectBound 1, 1, 15.0#
3756             ExpectBound 2, 1, 10.0#
        Case 37
3758             ExpectVolume 392.7#
3759             ExpectSize 0, 5.0#
3760             ExpectSize 1, 5.0#
3761             ExpectSize 2, 20.0#
        Case 38
3763             ExpectVolume 12000.0#
3764             ExpectBound 0, -1, 0.0#
3765             ExpectBound 1, -1, 0.0#
3766             ExpectBound 2, -1, 0.0#
3767             ExpectBound 0, 1, 100.0#
3768             ExpectBound 1, 1, 60.0#
3769             ExpectBound 2, 1, 2.0#
3770             ExpectSheet "bend_radius", 1.0#
3771             ExpectSheet "k_factor", 0.44#
3772             ExpectSheet "thickness", 2.0#
        Case 39
3774             ExpectVolume 15000.0#
3775             ExpectBound 0, -1, 0.0#
3776             ExpectBound 1, -1, 0.0#
3777             ExpectBound 2, -1, 0.0#
3778             ExpectBound 0, 1, 100.0#
3779             ExpectBound 1, 1, 60.0#
3780             ExpectBound 2, 1, 2.5#
3781             ExpectSheet "bend_radius", 1.0#
3782             ExpectSheet "k_factor", 0.44#
3783             ExpectSheet "thickness", 2.5#
        Case 40
3785             ExpectVolume 15428.32#
3786             ExpectBound 0, -1, 0.0#
3787             ExpectBound 1, -1, 0.0#
3788             ExpectBound 2, -1, 0.0#
3789             ExpectBound 0, 1, 100.0#
3790             ExpectBound 2, 1, 20.0#
3791             ExpectSheet "bend_radius", 1.0#
3792             ExpectSheet "k_factor", 0.44#
3793             ExpectSheet "thickness", 2.0#
        Case 41
3795             ExpectVolume 16428.32#
3796             ExpectBound 0, -1, 0.0#
3797             ExpectBound 1, -1, 0.0#
3798             ExpectBound 2, -1, 0.0#
3799             ExpectBound 0, 1, 100.0#
3800             ExpectBound 2, 1, 25.0#
3801             ExpectSheet "bend_radius", 1.0#
3802             ExpectSheet "k_factor", 0.44#
3803             ExpectSheet "thickness", 2.0#
        Case 42
3805             ExpectSheet "bend_radius", 1.0#
3806             ExpectSheet "k_factor", 0.44#
3807             ExpectSheet "thickness", 2.0#
        Case 43
3809             ExpectSheet "bend_radius", 1.0#
3810             ExpectSheet "k_factor", 0.44#
3811             ExpectSheet "thickness", 2.0#
        Case 44
3813             ExpectSheet "bend_radius", 1.0#
3814             ExpectSheet "k_factor", 0.44#
3815             ExpectSheet "thickness", 2.0#
        Case 45
3817             ExpectBound 0, -1, 0.0#
3818             ExpectBound 1, -1, 0.0#
3819             ExpectBound 2, -1, 0.0#
3820             ExpectBound 0, 1, 100.0#
3821             ExpectBound 2, 1, 20.0#
3822             ExpectSheet "bend_radius", 1.0#
3823             ExpectSheet "k_factor", 0.44#
3824             ExpectSheet "thickness", 2.0#
        Case 46
3826             ExpectBound 0, -1, 0.0#
3827             ExpectBound 1, -1, 0.0#
3828             ExpectBound 2, -1, 0.0#
3829             ExpectBound 0, 1, 100.0#
3830             ExpectBound 2, 1, 20.0#
3831             ExpectSheet "bend_radius", 1.0#
3832             ExpectSheet "k_factor", 0.44#
3833             ExpectSheet "thickness", 2.0#
        Case 47
3835             ExpectVolume 15428.32#
3836             ExpectBound 0, -1, 0.0#
3837             ExpectBound 1, -1, 0.0#
3838             ExpectBound 2, -1, 0.0#
3839             ExpectBound 0, 1, 100.0#
3840             ExpectBound 2, 1, 20.0#
3841             ExpectSheet "bend_radius", 1.0#
3842             ExpectSheet "k_factor", 0.44#
3843             ExpectSheet "thickness", 2.0#
        Case 49
3845             ExpectBound 0, -1, 0.0#
3846             ExpectBound 1, -1, 0.0#
3847             ExpectBound 2, -1, 0.0#
3848             ExpectBound 2, 1, 20.0#
3849             ExpectSheet "bend_radius", 1.0#
3850             ExpectSheet "k_factor", 0.44#
3851             ExpectSheet "thickness", 2.0#
        Case 50
3853             ExpectBound 0, -1, 0.0#
3854             ExpectBound 1, -1, 0.0#
3855             ExpectBound 2, -1, 0.0#
3856             ExpectBound 2, 1, 20.0#
3857             ExpectSheet "bend_radius", 1.0#
3858             ExpectSheet "k_factor", 0.44#
3859             ExpectSheet "thickness", 2.0#
        Case 51
3861             ExpectBound 0, -1, 0.0#
3862             ExpectBound 1, -1, 0.0#
3863             ExpectBound 2, -1, 0.0#
3864             ExpectBound 2, 1, 20.0#
3865             ExpectSheet "bend_radius", 1.0#
3866             ExpectSheet "k_factor", 0.44#
3867             ExpectSheet "thickness", 2.0#
        Case 52
3869             ExpectBound 0, -1, 0.0#
3870             ExpectBound 1, -1, 0.0#
3871             ExpectBound 2, -1, 0.0#
3872             ExpectBound 2, 1, 20.0#
3873             ExpectSheet "bend_radius", 1.0#
3874             ExpectSheet "k_factor", 0.44#
3875             ExpectSheet "thickness", 2.0#
        Case 53
3877             ExpectBound 0, -1, 0.0#
3878             ExpectBound 1, -1, 0.0#
3879             ExpectBound 2, -1, 0.0#
3880             ExpectBound 2, 1, 20.0#
3881             ExpectSheet "bend_radius", 1.0#
3882             ExpectSheet "k_factor", 0.44#
3883             ExpectSheet "thickness", 2.0#
        Case 54
3885             ExpectBound 0, -1, 0.0#
3886             ExpectBound 1, -1, 0.0#
3887             ExpectBound 2, -1, 0.0#
3888             ExpectBound 2, 1, 20.0#
3889             ExpectSheet "bend_radius", 1.0#
3890             ExpectSheet "k_factor", 0.44#
3891             ExpectSheet "thickness", 2.0#
        Case 55
3893             ExpectVolume 16970.8#
3894             ExpectSheet "bend_radius", 1.0#
3895             ExpectSheet "k_factor", 0.44#
3896             ExpectSheet "thickness", 2.0#
        Case 56
3898             ExpectVolume 17027.88#
3899             ExpectSheet "bend_radius", 1.0#
3900             ExpectSheet "k_factor", 0.44#
3901             ExpectSheet "thickness", 2.0#
        Case 60
3903             ExpectVolume 16970.8#
3904             ExpectSheet "bend_radius", 1.0#
3905             ExpectSheet "k_factor", 0.44#
3906             ExpectSheet "thickness", 2.0#
        Case 61
3908             ExpectSheet "bend_radius", 1.0#
3909             ExpectSheet "k_factor", 0.44#
3910             ExpectSheet "thickness", 2.0#
        Case 62
3912             ExpectBound 0, -1, 0.0#
3913             ExpectBound 1, -1, 0.0#
3914             ExpectBound 2, -1, 0.0#
3915             ExpectBound 2, 1, 20.0#
3916             ExpectSheet "bend_radius", 1.0#
3917             ExpectSheet "k_factor", 0.44#
3918             ExpectSheet "thickness", 2.0#
        Case 63
3920             ExpectVolume 15428.32#
3921             ExpectSheet "bend_radius", 1.0#
3922             ExpectSheet "k_factor", 0.44#
3923             ExpectSheet "thickness", 2.0#
        Case 64
3925             ExpectVolume 15428.32#
3926             ExpectSheet "bend_radius", 1.0#
3927             ExpectSheet "k_factor", 0.44#
3928             ExpectSheet "thickness", 2.0#
        Case 65
3930             ExpectVolume 15428.32#
3931             ExpectSheet "bend_radius", 1.0#
3932             ExpectSheet "k_factor", 0.44#
3933             ExpectSheet "thickness", 2.0#
        Case 66
3935             ExpectVolume 15428.32#
3936             ExpectSheet "bend_radius", 1.0#
3937             ExpectSheet "k_factor", 0.44#
3938             ExpectSheet "thickness", 2.0#
        Case 67
3940             ExpectVolume 11996.14#
3941             ExpectBound 0, -1, 0.0#
3942             ExpectBound 1, -1, 0.0#
3943             ExpectBound 2, -1, 0.0#
3944             ExpectBound 0, 1, 100.0#
3945             ExpectBound 1, 1, 60.0#
3946             ExpectBound 2, 1, 2.0#
3947             ExpectSheet "bend_radius", 1.0#
3948             ExpectSheet "k_factor", 0.44#
3949             ExpectSheet "thickness", 2.0#
        Case 68
3951             ExpectVolume 11989.27#
3952             ExpectBound 0, -1, 0.0#
3953             ExpectBound 1, -1, 0.0#
3954             ExpectBound 2, -1, 0.0#
3955             ExpectBound 0, 1, 100.0#
3956             ExpectBound 1, 1, 60.0#
3957             ExpectBound 2, 1, 2.0#
3958             ExpectSheet "bend_radius", 1.0#
3959             ExpectSheet "k_factor", 0.44#
3960             ExpectSheet "thickness", 2.0#
        Case 69
3962             ExpectVolume 11984.55#
3963             ExpectBound 0, -1, 0.0#
3964             ExpectBound 1, -1, 0.0#
3965             ExpectBound 2, -1, 0.0#
3966             ExpectBound 0, 1, 100.0#
3967             ExpectBound 1, 1, 60.0#
3968             ExpectBound 2, 1, 2.0#
3969             ExpectSheet "bend_radius", 1.0#
3970             ExpectSheet "k_factor", 0.44#
3971             ExpectSheet "thickness", 2.0#
        Case 70
3973             ExpectVolume 11943.45#
3974             ExpectBound 0, -1, 0.0#
3975             ExpectBound 1, -1, 0.0#
3976             ExpectBound 2, -1, 0.0#
3977             ExpectBound 0, 1, 100.0#
3978             ExpectBound 1, 1, 60.0#
3979             ExpectBound 2, 1, 2.0#
3980             ExpectSheet "bend_radius", 1.0#
3981             ExpectSheet "k_factor", 0.44#
3982             ExpectSheet "thickness", 2.0#
        Case 71
3984             ExpectVolume 11830.35#
3985             ExpectBound 0, -1, 0.0#
3986             ExpectBound 1, -1, 0.0#
3987             ExpectBound 2, -1, 0.0#
3988             ExpectBound 0, 1, 100.0#
3989             ExpectBound 1, 1, 60.0#
3990             ExpectBound 2, 1, 2.0#
3991             ExpectSheet "bend_radius", 1.0#
3992             ExpectSheet "k_factor", 0.44#
3993             ExpectSheet "thickness", 2.0#
        Case 72
3995             ExpectVolume 11660.71#
3996             ExpectBound 0, -1, 0.0#
3997             ExpectBound 1, -1, 0.0#
3998             ExpectBound 2, -1, 0.0#
3999             ExpectBound 0, 1, 100.0#
4000             ExpectBound 1, 1, 60.0#
4001             ExpectBound 2, 1, 2.0#
4002             ExpectSheet "bend_radius", 1.0#
4003             ExpectSheet "k_factor", 0.44#
4004             ExpectSheet "thickness", 2.0#
        Case 73
4006             ExpectVolume 11660.71#
4007             ExpectBound 0, -1, 0.0#
4008             ExpectBound 1, -1, 0.0#
4009             ExpectBound 2, -1, 0.0#
4010             ExpectBound 0, 1, 100.0#
4011             ExpectBound 1, 1, 60.0#
4012             ExpectBound 2, 1, 2.0#
4013             ExpectSheet "bend_radius", 1.0#
4014             ExpectSheet "k_factor", 0.44#
4015             ExpectSheet "thickness", 2.0#
        Case 97
4017             ExpectVolume 792.06#
4018             ExpectBound 0, -1, -11.0#
4019             ExpectBound 1, -1, -0.997#
4020             ExpectBound 2, -1, -11.0#
4021             ExpectBound 0, 1, 11.0#
4022             ExpectBound 1, 1, 20.997#
4023             ExpectBound 2, 1, 11.0#
        Case 98
4025             ExpectVolume 792.06#
4026             ExpectBound 0, -1, -11.0#
4027             ExpectBound 1, -1, -20.997#
4028             ExpectBound 2, -1, -11.0#
4029             ExpectBound 0, 1, 11.0#
4030             ExpectBound 1, 1, 0.997#
4031             ExpectBound 2, 1, 11.0#
        Case 99
4033             ExpectVolume 792.06#
4034             ExpectBound 0, -1, -11.0#
4035             ExpectBound 1, -1, -0.997#
4036             ExpectBound 2, -1, -11.0#
4037             ExpectBound 0, 1, 11.0#
4038             ExpectBound 1, 1, 20.997#
4039             ExpectBound 2, 1, 11.0#
        Case 100
4041             ExpectVolume 792.06#
4042             ExpectBound 0, -1, -11.0#
4043             ExpectBound 1, -1, -0.997#
4044             ExpectBound 2, -1, -11.0#
4045             ExpectBound 0, 1, 11.0#
4046             ExpectBound 1, 1, 20.997#
4047             ExpectBound 2, 1, 11.0#
        Case 101
4049             ExpectVolume 792.06#
4050             ExpectBound 0, -1, -11.0#
4051             ExpectBound 1, -1, -0.997#
4052             ExpectBound 2, -1, -11.0#
4053             ExpectBound 0, 1, 11.0#
4054             ExpectBound 1, 1, 20.997#
4055             ExpectBound 2, 1, 11.0#
        Case 102
4057             ExpectVolume 1580.51#
4058             ExpectBound 1, -1, -1.0#
4059             ExpectBound 1, 1, 1.0#
4060             ExpectSize 0, 59.512#
4061             ExpectSize 1, 2.0#
4062             ExpectSize 2, 57.023#
        Case 103
4064             ExpectBound 1, -1, -0.997#
4065             ExpectBound 1, 1, 20.998#
4066             ExpectSize 0, 28.612#
4067             ExpectSize 1, 21.995#
4068             ExpectSize 2, 28.173#
        Case 104
4070             ExpectBound 0, -1, -11.0#
4071             ExpectBound 1, -1, -0.997#
4072             ExpectBound 2, -1, -11.0#
4073             ExpectBound 0, 1, 11.0#
4074             ExpectBound 2, 1, 11.0#
        Case 105
4076             ExpectVolume 9608.63#
4077             ExpectBound 0, -1, 0.0#
4078             ExpectBound 1, -1, 0.0#
4079             ExpectBound 2, -1, 0.0#
4080             ExpectBound 0, 1, 40.0#
4081             ExpectBound 1, 1, 30.0#
4082             ExpectBound 2, 1, 30.0#
    End Select
4084     FinishChecks
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
4088     Select Case index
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
4200     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
4204     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
4210     Select Case index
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
4286             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4287             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
4289             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4290             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
4292             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4293             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
4295             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4296             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
4298             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4299             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
4301             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4302             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
4304             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4305             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
4307             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4308             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
4310             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4311             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
4313             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4314             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
4316             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4317             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4319             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4320             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4322             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4323             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4325             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4326             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4328             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4329             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4331             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4332             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4334             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4335             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4337             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4338             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4340             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4341             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4343             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4344             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4346             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4347             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4349             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4350             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4352             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4353             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
4364             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4373     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4376     doc.ClearSelection2 True
4377     StartSketch "XY", Nothing, 0.0#
4378     p = LocalPoint(0.0#, 0.0#, 0.0#)
4379     q = p
4380     p(0) = p(0) - 0.01#
4381     p(1) = p(1) - 0.015#
4382     q(0) = q(0) + 0.01#
4383     q(1) = q(1) + 0.015#
4384     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4385     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4387     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4388     EndEntity
4389     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4390     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4391     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4393     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4395     doc.SketchManager.InsertSketch True
4396     Set feature = NewestFeature()
4397     Remember "0", feature
4398     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4401     doc.ClearSelection2 True
4402     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4404     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4406     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4407     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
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
4440     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4443     doc.ClearSelection2 True
4444     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4446     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4448     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4449     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4458     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4459     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4461     doc.ClearSelection2 True
4462     StartSketch "XZ", Nothing, 0.0#
4463     p = LocalPoint(0.02#, 0.0#, 0.0#)
4464     q = LocalPoint(0.03#, 0.0#, 0.04#)
4465     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4466     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4468     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4469     EndEntity
4470     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4471     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4472     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4474     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4476     doc.SketchManager.InsertSketch True
4477     Set feature = NewestFeature()
4478     Remember "0", feature
4479     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4482     doc.ClearSelection2 True
4483     Set feature = Ref("last")
4484     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4486     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4488     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4490     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4492     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4493     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4502     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4503     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4505     doc.ClearSelection2 True
4506     StartSketch "XZ", Nothing, 0.0#
4507     p = LocalPoint(0.02#, 0.0#, 0.0#)
4508     q = LocalPoint(0.03#, 0.0#, 0.04#)
4509     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4510     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4512     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4513     EndEntity
4514     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4515     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4516     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4518     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4520     doc.SketchManager.InsertSketch True
4521     Set feature = NewestFeature()
4522     Remember "0", feature
4523     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4524     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4526     doc.ClearSelection2 True
4527     Set feature = Ref("last")
4528     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4530     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4532     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4534     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4536     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4537     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4546     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4547     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4549     doc.ClearSelection2 True
4550     StartSketch "XY", Nothing, 0.0#
4551     p = LocalPoint(0.0#, 0.0#, 0.0#)
4552     q = p
4553     p(0) = p(0) - 0.01#
4554     p(1) = p(1) - 0.015#
4555     q(0) = q(0) + 0.01#
4556     q(1) = q(1) + 0.015#
4557     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4558     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4560     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4561     EndEntity
4562     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4563     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4564     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4566     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4568     doc.SketchManager.InsertSketch True
4569     Set feature = NewestFeature()
4570     Remember "0", feature
4571     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4574     doc.ClearSelection2 True
4575     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4577     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4579     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4580     Remember "1", feature
4581     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4584     doc.ClearSelection2 True
4585     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4586     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4588     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4589     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4598     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4601     doc.ClearSelection2 True
4602     StartSketch "XY", Nothing, 0.0#
4603     p = LocalPoint(0.0#, 0.0#, 0.0#)
4604     q = p
4605     p(0) = p(0) - 0.01#
4606     p(1) = p(1) - 0.015#
4607     q(0) = q(0) + 0.01#
4608     q(1) = q(1) + 0.015#
4609     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4610     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4612     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4613     EndEntity
4614     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4615     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4616     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4618     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4620     doc.SketchManager.InsertSketch True
4621     Set feature = NewestFeature()
4622     Remember "0", feature
4623     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4624     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4626     doc.ClearSelection2 True
4627     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4629     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4631     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4632     Remember "1", feature
4633     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4636     doc.ClearSelection2 True
4637     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4638     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4640     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
4641     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4649     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4650     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4652     doc.ClearSelection2 True
4653     StartSketch "XY", Nothing, 0.0#
4654     p = LocalPoint(0.0#, 0.0#, 0.0#)
4655     q = p
4656     p(0) = p(0) - 0.01#
4657     p(1) = p(1) - 0.015#
4658     q(0) = q(0) + 0.01#
4659     q(1) = q(1) + 0.015#
4660     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4661     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4663     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4664     EndEntity
4665     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4666     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4667     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4669     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4671     doc.SketchManager.InsertSketch True
4672     Set feature = NewestFeature()
4673     Remember "0", feature
4674     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4677     doc.ClearSelection2 True
4678     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4680     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4682     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4683     Remember "1", feature
4684     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4685     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4687     doc.ClearSelection2 True
4688     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4690     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4691     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4692     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4700     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4703     doc.ClearSelection2 True
4704     StartSketch "XY", Nothing, 0.0#
4705     p = LocalPoint(0.0#, 0.0#, 0.0#)
4706     q = p
4707     p(0) = p(0) - 0.01#
4708     p(1) = p(1) - 0.015#
4709     q(0) = q(0) + 0.01#
4710     q(1) = q(1) + 0.015#
4711     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4712     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4714     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4715     EndEntity
4716     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4717     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4718     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4720     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4722     doc.SketchManager.InsertSketch True
4723     Set feature = NewestFeature()
4724     Remember "0", feature
4725     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4728     doc.ClearSelection2 True
4729     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4731     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4733     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4734     Remember "1", feature
4735     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
4736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4738     doc.ClearSelection2 True
4739     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4741     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4742     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4743     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4751     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4754     doc.ClearSelection2 True
4755     StartSketch "XY", Nothing, 0.0#
4756     p = LocalPoint(0.0#, 0.0#, 0.0#)
4757     q = p
4758     p(0) = p(0) - 0.01#
4759     p(1) = p(1) - 0.015#
4760     q(0) = q(0) + 0.01#
4761     q(1) = q(1) + 0.015#
4762     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4763     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4765     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4766     EndEntity
4767     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4768     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4769     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4771     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4773     doc.SketchManager.InsertSketch True
4774     Set feature = NewestFeature()
4775     Remember "0", feature
4776     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4777     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4779     doc.ClearSelection2 True
4780     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4782     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4784     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4785     Remember "1", feature
4786     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4787     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4789     doc.ClearSelection2 True
4790     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
4791     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4793     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4794     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4795     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
4805     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4806     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4808     doc.ClearSelection2 True
4809     StartSketch "XY", Nothing, 0.0#
4810     p = LocalPoint(0.0#, 0.0#, 0.0#)
4811     q = p
4812     p(0) = p(0) - 0.01#
4813     p(1) = p(1) - 0.015#
4814     q(0) = q(0) + 0.01#
4815     q(1) = q(1) + 0.015#
4816     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4817     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4819     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4820     EndEntity
4821     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4822     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4823     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4825     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4827     doc.SketchManager.InsertSketch True
4828     Set feature = NewestFeature()
4829     Remember "0", feature
4830     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4833     doc.ClearSelection2 True
4834     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4836     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4838     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4839     Remember "1", feature
4840     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
4841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4843     doc.ClearSelection2 True
4844     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
4845     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
4846     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
4847     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4849     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
4850     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
4851     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
4852     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
4853     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
4863     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4866     doc.ClearSelection2 True
4867     StartSketch "XY", Nothing, 0.0#
4868     p = LocalPoint(0.0#, 0.0#, 0.0#)
4869     q = p
4870     p(0) = p(0) - 0.01#
4871     p(1) = p(1) - 0.015#
4872     q(0) = q(0) + 0.01#
4873     q(1) = q(1) + 0.015#
4874     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4875     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4877     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4878     EndEntity
4879     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4880     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4881     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4883     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4885     doc.SketchManager.InsertSketch True
4886     Set feature = NewestFeature()
4887     Remember "0", feature
4888     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4889     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4891     doc.ClearSelection2 True
4892     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4894     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4896     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4897     Remember "1", feature
4898     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
4899     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4901     doc.ClearSelection2 True
4902     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
4903     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
4904     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
4905     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4907     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
4908     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
4909     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
4910     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
4911     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4919     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4920     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4922     doc.ClearSelection2 True
4923     StartSketch "XY", Nothing, 0.0#
4924     p = LocalPoint(0.0#, 0.0#, 0.0#)
4925     q = p
4926     p(0) = p(0) - 0.01#
4927     p(1) = p(1) - 0.015#
4928     q(0) = q(0) + 0.01#
4929     q(1) = q(1) + 0.015#
4930     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4931     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4933     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4934     EndEntity
4935     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4936     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4937     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4939     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4941     doc.SketchManager.InsertSketch True
4942     Set feature = NewestFeature()
4943     Remember "0", feature
4944     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4947     doc.ClearSelection2 True
4948     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4950     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4952     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4953     Remember "1", feature
4954     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
4955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4957     doc.ClearSelection2 True
4958     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4960     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
4961     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4962     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4970     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4973     doc.ClearSelection2 True
4974     StartSketch "XY", Nothing, 0.0#
4975     p = LocalPoint(0.0#, 0.0#, 0.0#)
4976     q = p
4977     p(0) = p(0) - 0.01#
4978     p(1) = p(1) - 0.015#
4979     q(0) = q(0) + 0.01#
4980     q(1) = q(1) + 0.015#
4981     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4982     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4984     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4985     EndEntity
4986     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4987     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4988     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4990     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4992     doc.SketchManager.InsertSketch True
4993     Set feature = NewestFeature()
4994     Remember "0", feature
4995     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4998     doc.ClearSelection2 True
4999     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5001     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5003     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5004     Remember "1", feature
5005     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
5006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5008     doc.ClearSelection2 True
5009     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5011     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
5012     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5013     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5021     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5022     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5024     doc.ClearSelection2 True
5025     StartSketch "XY", Nothing, 0.0#
5026     p = LocalPoint(0.0#, 0.0#, 0.0#)
5027     q = p
5028     p(0) = p(0) - 0.01#
5029     p(1) = p(1) - 0.015#
5030     q(0) = q(0) + 0.01#
5031     q(1) = q(1) + 0.015#
5032     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5033     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5035     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5036     EndEntity
5037     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5038     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5039     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5041     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5043     doc.SketchManager.InsertSketch True
5044     Set feature = NewestFeature()
5045     Remember "0", feature
5046     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5049     doc.ClearSelection2 True
5050     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5052     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5054     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5055     Remember "1", feature
5056     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5059     doc.ClearSelection2 True
5060     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5061     If swMajor >= 34 Then
5062         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5064         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5067         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
5069     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5070     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5078     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5081     doc.ClearSelection2 True
5082     StartSketch "XY", Nothing, 0.0#
5083     p = LocalPoint(0.0#, 0.0#, 0.0#)
5084     q = p
5085     p(0) = p(0) - 0.01#
5086     p(1) = p(1) - 0.015#
5087     q(0) = q(0) + 0.01#
5088     q(1) = q(1) + 0.015#
5089     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5090     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5092     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5093     EndEntity
5094     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5095     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5096     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5098     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5100     doc.SketchManager.InsertSketch True
5101     Set feature = NewestFeature()
5102     Remember "0", feature
5103     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5106     doc.ClearSelection2 True
5107     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5109     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5111     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5112     Remember "1", feature
5113     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
5114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5116     doc.ClearSelection2 True
5117     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
5118     If swMajor >= 34 Then
5119         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5121         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
5124         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
5126     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5127     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5135     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5138     doc.ClearSelection2 True
5139     StartSketch "XY", Nothing, 0.0#
5140     p = LocalPoint(0.0#, 0.0#, 0.0#)
5141     q = p
5142     p(0) = p(0) - 0.01#
5143     p(1) = p(1) - 0.015#
5144     q(0) = q(0) + 0.01#
5145     q(1) = q(1) + 0.015#
5146     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5147     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5149     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5150     EndEntity
5151     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5152     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5153     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5155     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5157     doc.SketchManager.InsertSketch True
5158     Set feature = NewestFeature()
5159     Remember "0", feature
5160     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5163     doc.ClearSelection2 True
5164     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5166     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5168     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5169     Remember "1", feature
5170     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5173     doc.ClearSelection2 True
5174     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
5175     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5176     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5184     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5187     doc.ClearSelection2 True
5188     StartSketch "XY", Nothing, 0.0#
5189     p = LocalPoint(0.0#, 0.0#, 0.0#)
5190     q = p
5191     p(0) = p(0) - 0.01#
5192     p(1) = p(1) - 0.015#
5193     q(0) = q(0) + 0.01#
5194     q(1) = q(1) + 0.015#
5195     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5196     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5198     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5199     EndEntity
5200     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5201     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5202     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5204     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5206     doc.SketchManager.InsertSketch True
5207     Set feature = NewestFeature()
5208     Remember "0", feature
5209     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5212     doc.ClearSelection2 True
5213     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5215     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5217     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5218     Remember "1", feature
5219     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
5220     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5222     doc.ClearSelection2 True
5223     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
5224     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
5225     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5233     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5236     doc.ClearSelection2 True
5237     StartSketch "XY", Nothing, 0.0#
5238     p = LocalPoint(0.0#, 0.0#, 0.0#)
5239     q = p
5240     p(0) = p(0) - 0.01#
5241     p(1) = p(1) - 0.015#
5242     q(0) = q(0) + 0.01#
5243     q(1) = q(1) + 0.015#
5244     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5245     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5247     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5248     EndEntity
5249     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5250     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5251     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5253     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5255     doc.SketchManager.InsertSketch True
5256     Set feature = NewestFeature()
5257     Remember "0", feature
5258     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5261     doc.ClearSelection2 True
5262     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5264     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5266     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5267     Remember "1", feature
5268     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
5269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5271     doc.ClearSelection2 True
5272     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5274     doc.InsertFeatureShell 0.0015#, False
5275     Set feature = NewestFeature()
5276     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5278     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5279     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5287     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5288     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5290     doc.ClearSelection2 True
5291     StartSketch "XY", Nothing, 0.0#
5292     p = LocalPoint(0.0#, 0.0#, 0.0#)
5293     q = p
5294     p(0) = p(0) - 0.01#
5295     p(1) = p(1) - 0.015#
5296     q(0) = q(0) + 0.01#
5297     q(1) = q(1) + 0.015#
5298     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5299     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5301     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5302     EndEntity
5303     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5304     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5305     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5307     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5309     doc.SketchManager.InsertSketch True
5310     Set feature = NewestFeature()
5311     Remember "0", feature
5312     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5313     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5315     doc.ClearSelection2 True
5316     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5318     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5320     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5321     Remember "1", feature
5322     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5325     doc.ClearSelection2 True
5326     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5328     doc.InsertFeatureShell 0.002#, False
5329     Set feature = NewestFeature()
5330     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5332     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5333     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5344     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5345     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5347     doc.ClearSelection2 True
5348     StartSketch "XY", Nothing, 0.0#
5349     p = LocalPoint(0.0#, 0.0#, 0.0#)
5350     q = LocalPoint(0.06#, 0.04#, 0.0#)
5351     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5352     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5354     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5355     EndEntity
5356     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5357     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5358     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5360     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5362     doc.SketchManager.InsertSketch True
5363     Set feature = NewestFeature()
5364     Remember "0", feature
5365     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5368     doc.ClearSelection2 True
5369     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5371     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5373     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5374     Remember "1", feature
5375     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5378     doc.ClearSelection2 True
5379     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5380     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5382     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5383     Remember "hole", feature
5384     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5385     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5387     doc.ClearSelection2 True
5388     Set axis1 = WorldAxis(1, 0, 0)
5389     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5391     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5393     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5395     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5396     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5398     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5400     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5401     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5412     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5415     doc.ClearSelection2 True
5416     StartSketch "XY", Nothing, 0.0#
5417     p = LocalPoint(0.0#, 0.0#, 0.0#)
5418     q = LocalPoint(0.06#, 0.04#, 0.0#)
5419     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5420     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5422     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5423     EndEntity
5424     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5425     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5426     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5428     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5430     doc.SketchManager.InsertSketch True
5431     Set feature = NewestFeature()
5432     Remember "0", feature
5433     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5436     doc.ClearSelection2 True
5437     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5439     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5441     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5442     Remember "1", feature
5443     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5444     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5446     doc.ClearSelection2 True
5447     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5448     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5450     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5451     Remember "hole", feature
5452     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5453     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5455     doc.ClearSelection2 True
5456     Set axis1 = WorldAxis(1, 0, 0)
5457     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5459     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5461     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5463     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5464     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5466     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5468     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5469     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5478     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5481     doc.ClearSelection2 True
5482     StartSketch "XY", Nothing, 0.0#
5483     p = LocalPoint(0.0#, 0.0#, 0.0#)
5484     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5485     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5487     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5488     EndEntity
5489     Require segment, "Sketch entity creation failed"
5490     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5492     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5494     doc.SketchManager.InsertSketch True
5495     Set feature = NewestFeature()
5496     Remember "0", feature
5497     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5498     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5500     doc.ClearSelection2 True
5501     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5503     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5505     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5506     Remember "1", feature
5507     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5508     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5510     doc.ClearSelection2 True
5511     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5512     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5514     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5515     Remember "hole", feature
5516     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5519     doc.ClearSelection2 True
5520     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5522     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5524     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5525     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5527     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5529     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
5530     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5539     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5542     doc.ClearSelection2 True
5543     StartSketch "XY", Nothing, 0.0#
5544     p = LocalPoint(0.0#, 0.0#, 0.0#)
5545     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5546     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5548     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5549     EndEntity
5550     Require segment, "Sketch entity creation failed"
5551     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5553     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5555     doc.SketchManager.InsertSketch True
5556     Set feature = NewestFeature()
5557     Remember "0", feature
5558     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5561     doc.ClearSelection2 True
5562     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5564     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5566     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5567     Remember "1", feature
5568     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5569     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5571     doc.ClearSelection2 True
5572     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5573     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5575     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5576     Remember "hole", feature
5577     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5580     doc.ClearSelection2 True
5581     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5583     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5585     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5586     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5588     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5590     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
5591     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5599     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5600     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5602     doc.ClearSelection2 True
5603     StartSketch "XY", Nothing, 0.0#
5604     p = LocalPoint(0.0#, 0.0#, 0.0#)
5605     q = p
5606     p(0) = p(0) - 0.01#
5607     p(1) = p(1) - 0.015#
5608     q(0) = q(0) + 0.01#
5609     q(1) = q(1) + 0.015#
5610     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5611     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5613     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5614     EndEntity
5615     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5616     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5617     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5619     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5621     doc.SketchManager.InsertSketch True
5622     Set feature = NewestFeature()
5623     Remember "0", feature
5624     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5627     doc.ClearSelection2 True
5628     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5630     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5632     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5633     Remember "1", feature
5634     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5635     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5637     doc.ClearSelection2 True
5638     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5639     p = LocalPoint(0.0#, 0.015#, 0.005#)
5640     q = p
5641     p(0) = p(0) - 0.0025#
5642     p(1) = p(1) - 0.0025#
5643     q(0) = q(0) + 0.0025#
5644     q(1) = q(1) + 0.0025#
5645     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5646     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5648     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5649     EndEntity
5650     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5651     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5652     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5656     doc.SketchManager.InsertSketch True
5657     Set feature = NewestFeature()
5658     Remember "boss_profile", feature
5659     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5662     doc.ClearSelection2 True
5663     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5665     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5667     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5668     Remember "boss", feature
5669     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5672     doc.ClearSelection2 True
5673     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5675     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5677     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5678     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5680     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5682     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5683     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5691     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5694     doc.ClearSelection2 True
5695     StartSketch "XY", Nothing, 0.0#
5696     p = LocalPoint(0.0#, 0.0#, 0.0#)
5697     q = p
5698     p(0) = p(0) - 0.01#
5699     p(1) = p(1) - 0.015#
5700     q(0) = q(0) + 0.01#
5701     q(1) = q(1) + 0.015#
5702     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5703     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5705     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5706     EndEntity
5707     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5708     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5709     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5711     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5713     doc.SketchManager.InsertSketch True
5714     Set feature = NewestFeature()
5715     Remember "0", feature
5716     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5717     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5719     doc.ClearSelection2 True
5720     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5722     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5724     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5725     Remember "1", feature
5726     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5727     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5729     doc.ClearSelection2 True
5730     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5731     p = LocalPoint(0.0#, 0.015#, 0.005#)
5732     q = p
5733     p(0) = p(0) - 0.003#
5734     p(1) = p(1) - 0.0025#
5735     q(0) = q(0) + 0.003#
5736     q(1) = q(1) + 0.0025#
5737     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5738     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5740     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5741     EndEntity
5742     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5743     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5744     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5746     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5748     doc.SketchManager.InsertSketch True
5749     Set feature = NewestFeature()
5750     Remember "boss_profile", feature
5751     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5754     doc.ClearSelection2 True
5755     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5757     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5759     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5760     Remember "boss", feature
5761     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5762     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5764     doc.ClearSelection2 True
5765     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5767     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5769     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5770     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5772     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5774     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5775     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
5784     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
5785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5787     doc.ClearSelection2 True
5788     StartSketch "XY", Nothing, 0.0#
5789     p = LocalPoint(0.0#, 0.0#, 0.0#)
5790     q = LocalPoint(0.03#, 0.0#, 0.0#)
5791     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5792     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5794     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5795     EndEntity
5796     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5798     segment.ConstructionGeometry = False
5799     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5800     p = LocalPoint(0.03#, 0.0#, 0.0#)
5801     q = LocalPoint(0.04#, 0.01#, 0.0#)
5802     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
5803     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
5804     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
5806     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
5807     EndEntity
5808     Require segment, "Sketch entity creation failed"
5809     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
5810     p = LocalPoint(0.04#, 0.01#, 0.0#)
5811     q = LocalPoint(0.04#, 0.03#, 0.0#)
5812     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5813     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5815     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5816     EndEntity
5817     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5819     segment.ConstructionGeometry = False
5820     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5822     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5824     doc.SketchManager.InsertSketch True
5825     Set feature = NewestFeature()
5826     Remember "path", feature
5827     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5830     doc.ClearSelection2 True
5831     StartSketch "YZ", Nothing, 0.0#
5832     p = LocalPoint(0.0#, 0.0#, 0.0#)
5833     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
5834     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5836     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
5837     EndEntity
5838     Require segment, "Sketch entity creation failed"
5839     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5841     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5843     doc.SketchManager.InsertSketch True
5844     Set feature = NewestFeature()
5845     Remember "profile", feature
5846     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5849     doc.ClearSelection2 True
5850     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5852     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5853     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5855     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5857     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5858     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
5867     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
5868     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5870     doc.ClearSelection2 True
5871     StartSketch "XY", Nothing, 0.0#
5872     p = LocalPoint(0.0#, 0.0#, 0.0#)
5873     q = LocalPoint(0.03#, 0.0#, 0.0#)
5874     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5875     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5877     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5878     EndEntity
5879     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5881     segment.ConstructionGeometry = False
5882     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5883     p = LocalPoint(0.03#, 0.0#, 0.0#)
5884     q = LocalPoint(0.04#, 0.01#, 0.0#)
5885     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
5886     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
5887     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
5889     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
5890     EndEntity
5891     Require segment, "Sketch entity creation failed"
5892     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
5893     p = LocalPoint(0.04#, 0.01#, 0.0#)
5894     q = LocalPoint(0.04#, 0.03#, 0.0#)
5895     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5896     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5898     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5899     EndEntity
5900     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5902     segment.ConstructionGeometry = False
5903     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5905     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5907     doc.SketchManager.InsertSketch True
5908     Set feature = NewestFeature()
5909     Remember "path", feature
5910     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5913     doc.ClearSelection2 True
5914     StartSketch "YZ", Nothing, 0.0#
5915     p = LocalPoint(0.0#, 0.0#, 0.0#)
5916     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
5917     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5919     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
5920     EndEntity
5921     Require segment, "Sketch entity creation failed"
5922     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5924     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5926     doc.SketchManager.InsertSketch True
5927     Set feature = NewestFeature()
5928     Remember "profile", feature
5929     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5930     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5932     doc.ClearSelection2 True
5933     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5935     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5936     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5938     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5940     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5941     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5950     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
5951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5953     doc.ClearSelection2 True
5954     StartSketch "XY", Nothing, 0.0#
5955     p = LocalPoint(0.0#, 0.0#, 0.0#)
5956     q = p
5957     p(0) = p(0) - 0.01#
5958     p(1) = p(1) - 0.01#
5959     q(0) = q(0) + 0.01#
5960     q(1) = q(1) + 0.01#
5961     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5962     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5964     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5965     EndEntity
5966     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5967     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5968     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5970     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5972     doc.SketchManager.InsertSketch True
5973     Set feature = NewestFeature()
5974     Remember "bottom", feature
5975     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
5976     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5978     doc.ClearSelection2 True
5979     StartSketch "XY", Nothing, 0.03#
5980     p = LocalPoint(0.0#, 0.0#, 0.03#)
5981     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5982     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5984     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5985     EndEntity
5986     Require segment, "Sketch entity creation failed"
5987     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5991     doc.SketchManager.InsertSketch True
5992     Set feature = NewestFeature()
5993     Remember "top", feature
5994     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
5995     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5997     doc.ClearSelection2 True
5998     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6000     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6001     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6003     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6005     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6006     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6015     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
6016     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6018     doc.ClearSelection2 True
6019     StartSketch "XY", Nothing, 0.0#
6020     p = LocalPoint(0.0#, 0.0#, 0.0#)
6021     q = p
6022     p(0) = p(0) - 0.01#
6023     p(1) = p(1) - 0.01#
6024     q(0) = q(0) + 0.01#
6025     q(1) = q(1) + 0.01#
6026     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6027     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6029     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6030     EndEntity
6031     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6032     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6033     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6035     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6037     doc.SketchManager.InsertSketch True
6038     Set feature = NewestFeature()
6039     Remember "bottom", feature
6040     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
6041     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6043     doc.ClearSelection2 True
6044     StartSketch "XY", Nothing, 0.04#
6045     p = LocalPoint(0.0#, 0.0#, 0.04#)
6046     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6047     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6049     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6050     EndEntity
6051     Require segment, "Sketch entity creation failed"
6052     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6054     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6056     doc.SketchManager.InsertSketch True
6057     Set feature = NewestFeature()
6058     Remember "top", feature
6059     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
6060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6062     doc.ClearSelection2 True
6063     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6065     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
6066     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6068     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
6070     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
6071     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6080     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
6081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6083     doc.ClearSelection2 True
6084     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6086     Set feature = doc.FirstFeature()
6087     Remember "0", feature
6088     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6091     doc.ClearSelection2 True
6092     StartSketch "XY", Nothing, 0.0#
6093     p = LocalPoint(0.0#, 0.0#, 0.0#)
6094     q = p
6095     p(0) = p(0) - 0.01#
6096     p(1) = p(1) - 0.015#
6097     q(0) = q(0) + 0.01#
6098     q(1) = q(1) + 0.015#
6099     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6100     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6102     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6103     EndEntity
6104     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6105     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6106     Set widthDimension = lastDimension
6107     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6109     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6111     doc.SketchManager.InsertSketch True
6112     Set feature = NewestFeature()
6113     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
6114     Set widthDimension = Nothing
6115     Remember "1", feature
6116     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6117     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6119     doc.ClearSelection2 True
6120     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6122     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6124     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6125     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6127     Set display = feature.GetFirstDisplayDimension()
6128     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6130     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
6131     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
6140     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
6141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6143     doc.ClearSelection2 True
6144     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
6146     Set feature = doc.FirstFeature()
6147     Remember "0", feature
6148     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
6149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6151     doc.ClearSelection2 True
6152     StartSketch "XY", Nothing, 0.0#
6153     p = LocalPoint(0.0#, 0.0#, 0.0#)
6154     q = p
6155     p(0) = p(0) - 0.0125#
6156     p(1) = p(1) - 0.015#
6157     q(0) = q(0) + 0.0125#
6158     q(1) = q(1) + 0.015#
6159     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6160     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6162     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6163     EndEntity
6164     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6165     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6166     Set widthDimension = lastDimension
6167     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6169     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6171     doc.SketchManager.InsertSketch True
6172     Set feature = NewestFeature()
6173     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
6174     Set widthDimension = Nothing
6175     Remember "1", feature
6176     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6179     doc.ClearSelection2 True
6180     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6182     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6184     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6185     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
6187     Set display = feature.GetFirstDisplayDimension()
6188     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
6190     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
6191     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6198     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
6199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6201     doc.ClearSelection2 True
6202     StartSketch "XY", Nothing, 0.015#
6203     p = LocalPoint(0.0#, 0.0#, 0.015#)
6204     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6205     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6207     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6208     EndEntity
6209     Require segment, "Sketch entity creation failed"
6210     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6212     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6214     doc.SketchManager.InsertSketch True
6215     Set feature = NewestFeature()
6216     Remember "0", feature
6217     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6220     doc.ClearSelection2 True
6221     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6223     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6225     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6226     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6233     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
6234     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6236     doc.ClearSelection2 True
6237     StartSketch "XY", Nothing, 0.02#
6238     p = LocalPoint(0.0#, 0.0#, 0.02#)
6239     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
6240     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6242     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
6243     EndEntity
6244     Require segment, "Sketch entity creation failed"
6245     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6247     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6249     doc.SketchManager.InsertSketch True
6250     Set feature = NewestFeature()
6251     Remember "0", feature
6252     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6255     doc.ClearSelection2 True
6256     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6258     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6260     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6261     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6269     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6272     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6274     doc.SketchManager.Insert3DSketch True
6275     p = Array(0.0#, 0.0#, 0.0#)
6276     q = Array(0.02#, 0.0#, 0.0#)
6277     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6278     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6280     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6281     EndEntity
6282     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6284     segment.ConstructionGeometry = False
6285     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6286     p = Array(0.02#, 0.0#, 0.0#)
6287     q = Array(0.02#, 0.02#, 0.01#)
6288     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6289     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6291     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6292     EndEntity
6293     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6295     segment.ConstructionGeometry = False
6296     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6298     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6300     doc.SketchManager.Insert3DSketch True
6301     Set feature = NewestFeature()
6302     Remember "path", feature
6303     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6306     doc.ClearSelection2 True
6307     StartSketch "YZ", Nothing, 0.0#
6308     p = LocalPoint(0.0#, 0.0#, 0.0#)
6309     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6310     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6312     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6313     EndEntity
6314     Require segment, "Sketch entity creation failed"
6315     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6317     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6319     doc.SketchManager.InsertSketch True
6320     Set feature = NewestFeature()
6321     Remember "profile", feature
6322     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6325     doc.ClearSelection2 True
6326     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6328     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6329     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6331     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6333     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6334     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6342     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6343     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6345     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6347     doc.SketchManager.Insert3DSketch True
6348     p = Array(0.0#, 0.0#, 0.0#)
6349     q = Array(0.02#, 0.0#, 0.0#)
6350     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6351     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6353     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6354     EndEntity
6355     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6357     segment.ConstructionGeometry = False
6358     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6359     p = Array(0.02#, 0.0#, 0.0#)
6360     q = Array(0.02#, 0.02#, 0.015#)
6361     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6362     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6364     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6365     EndEntity
6366     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6368     segment.ConstructionGeometry = False
6369     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6371     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6373     doc.SketchManager.Insert3DSketch True
6374     Set feature = NewestFeature()
6375     Remember "path", feature
6376     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6379     doc.ClearSelection2 True
6380     StartSketch "YZ", Nothing, 0.0#
6381     p = LocalPoint(0.0#, 0.0#, 0.0#)
6382     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6383     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6385     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6386     EndEntity
6387     Require segment, "Sketch entity creation failed"
6388     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6390     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6392     doc.SketchManager.InsertSketch True
6393     Set feature = NewestFeature()
6394     Remember "profile", feature
6395     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6398     doc.ClearSelection2 True
6399     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6401     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6402     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6404     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6406     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6407     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6416     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6417     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6419     doc.ClearSelection2 True
6420     StartSketch "XY", Nothing, 0.0#
6421     p = LocalPoint(0.0#, 0.0#, 0.0#)
6422     q = p
6423     p(0) = p(0) - 0.01#
6424     p(1) = p(1) - 0.015#
6425     q(0) = q(0) + 0.01#
6426     q(1) = q(1) + 0.015#
6427     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6428     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6430     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6431     EndEntity
6432     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6433     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6434     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6436     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6438     doc.SketchManager.InsertSketch True
6439     Set feature = NewestFeature()
6440     Remember "0", feature
6441     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6442     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6444     doc.ClearSelection2 True
6445     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6447     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6449     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6450     Remember "1", feature
6451     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6452     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6454     doc.ClearSelection2 True
6455     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6457     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6459     doc.GraphicsRedraw2
6460     Set feature = lastFeature
6461     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6470     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6473     doc.ClearSelection2 True
6474     StartSketch "XY", Nothing, 0.0#
6475     p = LocalPoint(0.0#, 0.0#, 0.0#)
6476     q = p
6477     p(0) = p(0) - 0.01#
6478     p(1) = p(1) - 0.015#
6479     q(0) = q(0) + 0.01#
6480     q(1) = q(1) + 0.015#
6481     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6482     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6484     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6485     EndEntity
6486     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6487     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6488     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6490     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6492     doc.SketchManager.InsertSketch True
6493     Set feature = NewestFeature()
6494     Remember "0", feature
6495     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6496     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6498     doc.ClearSelection2 True
6499     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6501     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6503     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6504     Remember "1", feature
6505     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6508     doc.ClearSelection2 True
6509     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6511     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6513     doc.GraphicsRedraw2
6514     Set feature = lastFeature
6515     Remember "2", feature
6516     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
6517     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6519     doc.ClearSelection2 True
6520     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6522     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6524     doc.GraphicsRedraw2
6525     Set feature = lastFeature
6526     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6533     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6536     doc.ClearSelection2 True
6537     StartSketch "XY", Nothing, 0.0#
6538     p = LocalPoint(0.0#, 0.0#, 0.0#)
6539     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6540     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6542     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6543     EndEntity
6544     Require segment, "Sketch entity creation failed"
6545     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6547     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6549     doc.SketchManager.InsertSketch True
6550     Set feature = NewestFeature()
6551     Remember "0", feature
6552     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6555     doc.ClearSelection2 True
6556     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6558     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6560     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6561     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6569     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6570     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6572     doc.ClearSelection2 True
6573     StartSketch "XY", Nothing, 0.0#
6574     p = LocalPoint(0.0#, 0.0#, 0.0#)
6575     q = LocalPoint(0.1#, 0.06#, 0.0#)
6576     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6577     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6579     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6580     EndEntity
6581     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6582     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6583     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6585     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6587     doc.SketchManager.InsertSketch True
6588     Set feature = NewestFeature()
6589     Remember "0", feature
6590     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6591     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6593     doc.ClearSelection2 True
6594     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6595     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6603     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6604     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6606     doc.ClearSelection2 True
6607     StartSketch "XY", Nothing, 0.0#
6608     p = LocalPoint(0.0#, 0.0#, 0.0#)
6609     q = LocalPoint(0.1#, 0.06#, 0.0#)
6610     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6611     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6613     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6614     EndEntity
6615     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6616     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6617     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6619     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6621     doc.SketchManager.InsertSketch True
6622     Set feature = NewestFeature()
6623     Remember "0", feature
6624     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6625     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6627     doc.ClearSelection2 True
6628     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
6629     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6638     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6639     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6641     doc.ClearSelection2 True
6642     StartSketch "XY", Nothing, 0.0#
6643     p = LocalPoint(0.0#, 0.0#, 0.0#)
6644     q = LocalPoint(0.1#, 0.06#, 0.0#)
6645     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6646     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6648     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6649     EndEntity
6650     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6651     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6652     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6656     doc.SketchManager.InsertSketch True
6657     Set feature = NewestFeature()
6658     Remember "0", feature
6659     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6662     doc.ClearSelection2 True
6663     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6664     Remember "1", feature
6665     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6668     doc.ClearSelection2 True
6669     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6670     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6671     Remember "2", feature
End Sub

Private Sub Build41()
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
6707     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6710     doc.ClearSelection2 True
6711     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6712     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6713     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6722     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6725     doc.ClearSelection2 True
6726     StartSketch "XY", Nothing, 0.0#
6727     p = LocalPoint(0.0#, 0.0#, 0.0#)
6728     q = LocalPoint(0.1#, 0.06#, 0.0#)
6729     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6730     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6732     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6733     EndEntity
6734     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6735     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6736     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6738     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6740     doc.SketchManager.InsertSketch True
6741     Set feature = NewestFeature()
6742     Remember "0", feature
6743     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6744     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6746     doc.ClearSelection2 True
6747     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6748     Remember "1", feature
6749     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6752     doc.ClearSelection2 True
6753     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6754     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6755     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6764     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6765     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6767     doc.ClearSelection2 True
6768     StartSketch "XY", Nothing, 0.0#
6769     p = LocalPoint(0.0#, 0.0#, 0.0#)
6770     q = LocalPoint(0.1#, 0.06#, 0.0#)
6771     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6772     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6774     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6775     EndEntity
6776     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6777     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6778     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6780     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6782     doc.SketchManager.InsertSketch True
6783     Set feature = NewestFeature()
6784     Remember "0", feature
6785     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6788     doc.ClearSelection2 True
6789     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6790     Remember "1", feature
6791     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6794     doc.ClearSelection2 True
6795     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6796     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6797     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6806     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6809     doc.ClearSelection2 True
6810     StartSketch "XY", Nothing, 0.0#
6811     p = LocalPoint(0.0#, 0.0#, 0.0#)
6812     q = LocalPoint(0.1#, 0.06#, 0.0#)
6813     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6814     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6816     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6817     EndEntity
6818     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6819     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6820     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6822     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6824     doc.SketchManager.InsertSketch True
6825     Set feature = NewestFeature()
6826     Remember "0", feature
6827     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6830     doc.ClearSelection2 True
6831     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6832     Remember "1", feature
6833     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6836     doc.ClearSelection2 True
6837     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6838     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
6839     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
6849     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6852     doc.ClearSelection2 True
6853     StartSketch "XY", Nothing, 0.0#
6854     p = LocalPoint(0.0#, 0.0#, 0.0#)
6855     q = LocalPoint(0.1#, 0.06#, 0.0#)
6856     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6857     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6859     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6860     EndEntity
6861     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6862     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6863     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6865     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6867     doc.SketchManager.InsertSketch True
6868     Set feature = NewestFeature()
6869     Remember "0", feature
6870     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6871     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6873     doc.ClearSelection2 True
6874     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6875     Remember "1", feature
6876     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6877     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6879     doc.ClearSelection2 True
6880     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6881     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
6882     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6883     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
6893     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6896     doc.ClearSelection2 True
6897     StartSketch "XY", Nothing, 0.0#
6898     p = LocalPoint(0.0#, 0.0#, 0.0#)
6899     q = LocalPoint(0.1#, 0.06#, 0.0#)
6900     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6901     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6903     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6904     EndEntity
6905     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6906     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6907     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6909     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6911     doc.SketchManager.InsertSketch True
6912     Set feature = NewestFeature()
6913     Remember "0", feature
6914     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6917     doc.ClearSelection2 True
6918     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6919     Remember "1", feature
6920     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6921     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6923     doc.ClearSelection2 True
6924     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6925     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
6926     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6927     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6936     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6939     doc.ClearSelection2 True
6940     StartSketch "XY", Nothing, 0.0#
6941     p = LocalPoint(0.0#, 0.0#, 0.0#)
6942     q = LocalPoint(0.1#, 0.06#, 0.0#)
6943     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6944     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6946     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6947     EndEntity
6948     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6949     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6950     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6952     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6954     doc.SketchManager.InsertSketch True
6955     Set feature = NewestFeature()
6956     Remember "0", feature
6957     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6960     doc.ClearSelection2 True
6961     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6962     Remember "1", feature
6963     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6966     doc.ClearSelection2 True
6967     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6968     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
6969     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6982     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6985     doc.ClearSelection2 True
6986     StartSketch "XY", Nothing, 0.0#
6987     p = LocalPoint(0.0#, 0.0#, 0.0#)
6988     q = LocalPoint(0.1#, 0.06#, 0.0#)
6989     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6990     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6992     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6993     EndEntity
6994     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6995     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6996     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6998     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7000     doc.SketchManager.InsertSketch True
7001     Set feature = NewestFeature()
7002     Remember "0", feature
7003     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7006     doc.ClearSelection2 True
7007     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7008     Remember "1", feature
7009     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7010     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7012     doc.ClearSelection2 True
7013     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7014     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7015     Set flangeEdges(0) = segment
7016     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7017     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7018     Set flangeEdges(1) = segment
7019     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7020     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7021     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7022     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7031     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7032     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7034     doc.ClearSelection2 True
7035     StartSketch "XY", Nothing, 0.0#
7036     p = LocalPoint(0.0#, 0.0#, 0.0#)
7037     q = LocalPoint(0.1#, 0.06#, 0.0#)
7038     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7039     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7041     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7042     EndEntity
7043     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7044     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7045     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7047     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7049     doc.SketchManager.InsertSketch True
7050     Set feature = NewestFeature()
7051     Remember "0", feature
7052     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7055     doc.ClearSelection2 True
7056     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7057     Remember "1", feature
7058     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7061     doc.ClearSelection2 True
7062     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7063     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7064     Set flangeEdges(0) = segment
7065     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7066     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7067     Set flangeEdges(1) = segment
7068     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7069     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7070     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
7071     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7080     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7083     doc.ClearSelection2 True
7084     StartSketch "XY", Nothing, 0.0#
7085     p = LocalPoint(0.0#, 0.0#, 0.0#)
7086     q = LocalPoint(0.1#, 0.06#, 0.0#)
7087     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7088     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7090     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7091     EndEntity
7092     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7093     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7094     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7096     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7098     doc.SketchManager.InsertSketch True
7099     Set feature = NewestFeature()
7100     Remember "0", feature
7101     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7104     doc.ClearSelection2 True
7105     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7106     Remember "1", feature
7107     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7110     doc.ClearSelection2 True
7111     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7112     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7113     Set flangeEdges(0) = segment
7114     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7115     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7116     Set flangeEdges(1) = segment
7117     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7118     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7119     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
7120     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7129     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7132     doc.ClearSelection2 True
7133     StartSketch "XY", Nothing, 0.0#
7134     p = LocalPoint(0.0#, 0.0#, 0.0#)
7135     q = LocalPoint(0.1#, 0.06#, 0.0#)
7136     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7137     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7139     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7140     EndEntity
7141     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7142     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7143     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7145     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7147     doc.SketchManager.InsertSketch True
7148     Set feature = NewestFeature()
7149     Remember "0", feature
7150     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7151     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7153     doc.ClearSelection2 True
7154     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7155     Remember "1", feature
7156     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7159     doc.ClearSelection2 True
7160     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7161     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7162     Set flangeEdges(0) = segment
7163     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7164     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7165     Set flangeEdges(1) = segment
7166     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7167     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7168     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
7169     Remember "2", feature
End Sub

Private Sub Build53()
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
7205     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7208     doc.ClearSelection2 True
7209     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7210     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7211     Set flangeEdges(0) = segment
7212     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7213     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7214     Set flangeEdges(1) = segment
7215     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7216     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
7217     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
7218     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7227     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7230     doc.ClearSelection2 True
7231     StartSketch "XY", Nothing, 0.0#
7232     p = LocalPoint(0.0#, 0.0#, 0.0#)
7233     q = LocalPoint(0.1#, 0.06#, 0.0#)
7234     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7235     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7237     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7238     EndEntity
7239     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7240     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7241     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7243     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7245     doc.SketchManager.InsertSketch True
7246     Set feature = NewestFeature()
7247     Remember "0", feature
7248     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7251     doc.ClearSelection2 True
7252     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7253     Remember "1", feature
7254     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7257     doc.ClearSelection2 True
7258     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7259     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7260     Set flangeEdges(0) = segment
7261     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7262     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7263     Set flangeEdges(1) = segment
7264     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7265     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
7266     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7267     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7276     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7277     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7279     doc.ClearSelection2 True
7280     StartSketch "XY", Nothing, 0.0#
7281     p = LocalPoint(0.0#, 0.0#, 0.0#)
7282     q = LocalPoint(0.1#, 0.06#, 0.0#)
7283     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7284     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7286     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7287     EndEntity
7288     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7289     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7290     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7292     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7294     doc.SketchManager.InsertSketch True
7295     Set feature = NewestFeature()
7296     Remember "0", feature
7297     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7298     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7300     doc.ClearSelection2 True
7301     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7302     Remember "1", feature
7303     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7306     doc.ClearSelection2 True
7307     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7308     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7309     Remember "2", feature
7310     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7313     doc.ClearSelection2 True
7314     p = Array(0.05#, 0.06#, 0.022#)
7315     p(2) = FlangeTop(p(2), 2, 1)
7316     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1)
7317     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7326     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7329     doc.ClearSelection2 True
7330     StartSketch "XY", Nothing, 0.0#
7331     p = LocalPoint(0.0#, 0.0#, 0.0#)
7332     q = LocalPoint(0.1#, 0.06#, 0.0#)
7333     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7334     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7336     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7337     EndEntity
7338     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7339     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7340     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7342     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7344     doc.SketchManager.InsertSketch True
7345     Set feature = NewestFeature()
7346     Remember "0", feature
7347     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7350     doc.ClearSelection2 True
7351     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7352     Remember "1", feature
7353     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7356     doc.ClearSelection2 True
7357     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7358     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7359     Remember "2", feature
7360     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7361     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7363     doc.ClearSelection2 True
7364     p = Array(0.05#, 0.06#, 0.022#)
7365     p(2) = FlangeTop(p(2), 2, 1)
7366     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1)
7367     Remember "3", feature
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
7388     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7391     doc.ClearSelection2 True
7392     StartSketch "XY", Nothing, 0.0#
7393     p = LocalPoint(0.0#, 0.0#, 0.0#)
7394     q = LocalPoint(0.1#, 0.06#, 0.0#)
7395     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7396     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7398     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7399     EndEntity
7400     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7401     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7402     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7404     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7406     doc.SketchManager.InsertSketch True
7407     Set feature = NewestFeature()
7408     Remember "0", feature
7409     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7410     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7412     doc.ClearSelection2 True
7413     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7414     Remember "1", feature
7415     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7416     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7418     doc.ClearSelection2 True
7419     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7420     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7421     Remember "2", feature
7422     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7423     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7425     doc.ClearSelection2 True
7426     p = Array(0.05#, 0.06#, 0.022#)
7427     p(2) = FlangeTop(p(2), 2, 1)
7428     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1)
7429     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7438     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7439     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7441     doc.ClearSelection2 True
7442     StartSketch "XY", Nothing, 0.0#
7443     p = LocalPoint(0.0#, 0.0#, 0.0#)
7444     q = LocalPoint(0.1#, 0.06#, 0.0#)
7445     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7446     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7448     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7449     EndEntity
7450     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7451     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7452     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7454     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7456     doc.SketchManager.InsertSketch True
7457     Set feature = NewestFeature()
7458     Remember "0", feature
7459     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7462     doc.ClearSelection2 True
7463     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7464     Remember "1", feature
7465     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7466     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7468     doc.ClearSelection2 True
7469     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7470     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7471     Remember "2", feature
7472     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7473     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7475     doc.ClearSelection2 True
7476     p = Array(0.05#, 0.06#, 0.022#)
7477     p(2) = FlangeTop(p(2), 2, 1)
7478     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1)
7479     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7488     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7491     doc.ClearSelection2 True
7492     StartSketch "XY", Nothing, 0.0#
7493     p = LocalPoint(0.0#, 0.0#, 0.0#)
7494     q = LocalPoint(0.1#, 0.06#, 0.0#)
7495     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7496     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7498     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7499     EndEntity
7500     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7501     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7502     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7504     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7506     doc.SketchManager.InsertSketch True
7507     Set feature = NewestFeature()
7508     Remember "0", feature
7509     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7512     doc.ClearSelection2 True
7513     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7514     Remember "1", feature
7515     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7518     doc.ClearSelection2 True
7519     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7520     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7521     Set flangeEdges(0) = segment
7522     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7523     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7524     Set flangeEdges(1) = segment
7525     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7526     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7527     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7528     Remember "2", feature
7529     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7530     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7532     doc.ClearSelection2 True
7533     Set feature = FoldedFlatPattern()
7534     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7543     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7546     doc.ClearSelection2 True
7547     StartSketch "XY", Nothing, 0.0#
7548     p = LocalPoint(0.0#, 0.0#, 0.0#)
7549     q = LocalPoint(0.1#, 0.06#, 0.0#)
7550     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7551     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7553     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7554     EndEntity
7555     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7556     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7557     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7559     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7561     doc.SketchManager.InsertSketch True
7562     Set feature = NewestFeature()
7563     Remember "0", feature
7564     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7565     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7567     doc.ClearSelection2 True
7568     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7569     Remember "1", feature
7570     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7573     doc.ClearSelection2 True
7574     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7575     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
7576     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7585     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7586     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7588     doc.ClearSelection2 True
7589     StartSketch "XY", Nothing, 0.0#
7590     p = LocalPoint(0.0#, 0.0#, 0.0#)
7591     q = LocalPoint(0.1#, 0.06#, 0.0#)
7592     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7593     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7595     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7596     EndEntity
7597     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7598     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7599     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7601     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7603     doc.SketchManager.InsertSketch True
7604     Set feature = NewestFeature()
7605     Remember "0", feature
7606     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7607     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7609     doc.ClearSelection2 True
7610     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7611     Remember "1", feature
7612     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7613     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7615     doc.ClearSelection2 True
7616     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7617     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7618     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7627     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7630     doc.ClearSelection2 True
7631     StartSketch "XY", Nothing, 0.0#
7632     p = LocalPoint(0.0#, 0.0#, 0.0#)
7633     q = LocalPoint(0.1#, 0.06#, 0.0#)
7634     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7635     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7637     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7638     EndEntity
7639     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7640     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7641     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7643     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7645     doc.SketchManager.InsertSketch True
7646     Set feature = NewestFeature()
7647     Remember "0", feature
7648     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7649     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7651     doc.ClearSelection2 True
7652     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7653     Remember "1", feature
7654     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7657     doc.ClearSelection2 True
7658     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7659     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7660     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7669     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7672     doc.ClearSelection2 True
7673     StartSketch "XY", Nothing, 0.0#
7674     p = LocalPoint(0.0#, 0.0#, 0.0#)
7675     q = LocalPoint(0.1#, 0.06#, 0.0#)
7676     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7677     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7679     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7680     EndEntity
7681     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7682     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7683     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7685     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7687     doc.SketchManager.InsertSketch True
7688     Set feature = NewestFeature()
7689     Remember "0", feature
7690     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7693     doc.ClearSelection2 True
7694     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7695     Remember "1", feature
7696     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7697     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7699     doc.ClearSelection2 True
7700     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7701     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
7702     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7710     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7711     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7713     doc.ClearSelection2 True
7714     StartSketch "XY", Nothing, 0.0#
7715     p = LocalPoint(0.0#, 0.0#, 0.0#)
7716     q = LocalPoint(0.1#, 0.06#, 0.0#)
7717     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7718     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7720     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7721     EndEntity
7722     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7723     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7724     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7726     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7728     doc.SketchManager.InsertSketch True
7729     Set feature = NewestFeature()
7730     Remember "0", feature
7731     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7734     doc.ClearSelection2 True
7735     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7736     Remember "1", feature
7737     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7738     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7740     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7742     doc.ClearSelection2 True
7743     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7744     Set feature = BreakCornerFeature(0.003#)
7745     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7753     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7756     doc.ClearSelection2 True
7757     StartSketch "XY", Nothing, 0.0#
7758     p = LocalPoint(0.0#, 0.0#, 0.0#)
7759     q = LocalPoint(0.1#, 0.06#, 0.0#)
7760     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7761     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7763     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7764     EndEntity
7765     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7766     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7767     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7769     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7771     doc.SketchManager.InsertSketch True
7772     Set feature = NewestFeature()
7773     Remember "0", feature
7774     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7775     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7777     doc.ClearSelection2 True
7778     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7779     Remember "1", feature
7780     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7781     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7783     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7785     doc.ClearSelection2 True
7786     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7787     Set feature = BreakCornerFeature(0.005#)
7788     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7796     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7797     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7799     doc.ClearSelection2 True
7800     StartSketch "XY", Nothing, 0.0#
7801     p = LocalPoint(0.0#, 0.0#, 0.0#)
7802     q = LocalPoint(0.1#, 0.06#, 0.0#)
7803     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7804     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7806     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7807     EndEntity
7808     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7809     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7810     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7812     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7814     doc.SketchManager.InsertSketch True
7815     Set feature = NewestFeature()
7816     Remember "0", feature
7817     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7820     doc.ClearSelection2 True
7821     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7822     Remember "1", feature
7823     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7826     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7828     doc.ClearSelection2 True
7829     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
7830     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
7831     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
7832     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
7833     Set feature = BreakCornerFeature(0.003#)
7834     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7843     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7846     doc.ClearSelection2 True
7847     StartSketch "XY", Nothing, 0.0#
7848     p = LocalPoint(0.0#, 0.0#, 0.0#)
7849     q = LocalPoint(0.1#, 0.06#, 0.0#)
7850     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7851     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7853     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7854     EndEntity
7855     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7856     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7857     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7859     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7861     doc.SketchManager.InsertSketch True
7862     Set feature = NewestFeature()
7863     Remember "0", feature
7864     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7867     doc.ClearSelection2 True
7868     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7869     Remember "1", feature
7870     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7871     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7873     doc.ClearSelection2 True
7874     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7875     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7877     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7878     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7889     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7892     doc.ClearSelection2 True
7893     StartSketch "XY", Nothing, 0.0#
7894     p = LocalPoint(0.0#, 0.0#, 0.0#)
7895     q = LocalPoint(0.1#, 0.06#, 0.0#)
7896     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7897     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7899     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7900     EndEntity
7901     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7902     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7903     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7905     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7907     doc.SketchManager.InsertSketch True
7908     Set feature = NewestFeature()
7909     Remember "0", feature
7910     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7913     doc.ClearSelection2 True
7914     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7915     Remember "1", feature
7916     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7919     doc.ClearSelection2 True
7920     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7921     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7923     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7924     Remember "hole", feature
7925     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7928     doc.ClearSelection2 True
7929     Set axis1 = WorldAxis(1, 0, 0)
7930     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7932     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7934     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7936     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7937     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7939     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7941     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
7942     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7953     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7954     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7956     doc.ClearSelection2 True
7957     StartSketch "XY", Nothing, 0.0#
7958     p = LocalPoint(0.0#, 0.0#, 0.0#)
7959     q = LocalPoint(0.1#, 0.06#, 0.0#)
7960     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7961     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7963     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7964     EndEntity
7965     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7966     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7967     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7969     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7971     doc.SketchManager.InsertSketch True
7972     Set feature = NewestFeature()
7973     Remember "0", feature
7974     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7977     doc.ClearSelection2 True
7978     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7979     Remember "1", feature
7980     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7983     doc.ClearSelection2 True
7984     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7985     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7987     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7988     Remember "hole", feature
7989     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7992     doc.ClearSelection2 True
7993     Set axis1 = WorldAxis(1, 0, 0)
7994     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7996     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7998     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8000     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8001     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8003     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8005     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8006     Remember "pattern", feature
8007     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8010     doc.ClearSelection2 True
8011     Set feature = ReferencePlane("YZ", 0.05#)
8012     Remember "4", feature
8013     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8014     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8016     doc.ClearSelection2 True
8017     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8019     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8021     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8022     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8024     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8025     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8027     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8029     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8030     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
8041     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
8042     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8044     doc.ClearSelection2 True
8045     StartSketch "XY", Nothing, 0.0#
8046     p = LocalPoint(0.0#, 0.0#, 0.0#)
8047     q = LocalPoint(0.1#, 0.06#, 0.0#)
8048     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8049     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
8051     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
8052     EndEntity
8053     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
8054     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
8055     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
8057     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8059     doc.SketchManager.InsertSketch True
8060     Set feature = NewestFeature()
8061     Remember "0", feature
8062     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8063     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8065     doc.ClearSelection2 True
8066     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
8067     Remember "1", feature
8068     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8069     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8071     doc.ClearSelection2 True
8072     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
8073     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8075     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8076     Remember "hole", feature
8077     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
8078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8080     doc.ClearSelection2 True
8081     Set axis1 = WorldAxis(1, 0, 0)
8082     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8084     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8086     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8088     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
8089     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8091     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8093     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
8094     Remember "pattern", feature
8095     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
8096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8098     doc.ClearSelection2 True
8099     Set feature = ReferencePlane("YZ", 0.05#)
8100     Remember "4", feature
8101     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
8102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8104     doc.ClearSelection2 True
8105     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
8107     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8109     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
8110     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8112     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
8113     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8115     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
8117     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
8118     Remember "5", feature
8119     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
8120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8122     doc.ClearSelection2 True
8123     Set feature = FoldedFlatPattern()
8124     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
8130     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8133     doc.ClearSelection2 True
8134     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8135     Set feature = InsertComponent("P01a", "block", transform, True)
8136     Remember "0", feature
8137     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8138     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8140     doc.ClearSelection2 True
8141     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8142     Set feature = InsertComponent("P02a", "ring", transform, False)
8143     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
8149     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8150     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8152     doc.ClearSelection2 True
8153     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8154     Set feature = InsertComponent("P01a", "block", transform, True)
8155     Remember "0", feature
8156     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8157     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8159     doc.ClearSelection2 True
8160     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8161     Set feature = InsertComponent("P02a", "ring", transform, False)
8162     Remember "1", feature
8163     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
8164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8166     doc.ClearSelection2 True
8167     Set feature = components("block")
8168     Ground feature, False
8169     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
8175     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8176     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8178     doc.ClearSelection2 True
8179     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8180     Set feature = InsertComponent("P01a", "block", transform, True)
8181     Remember "0", feature
8182     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8185     doc.ClearSelection2 True
8186     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8187     Set feature = InsertComponent("P02a", "ring", transform, False)
8188     Remember "1", feature
8189     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
8190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8192     doc.ClearSelection2 True
8193     Set feature = components("ring")
8194     Ground feature, True
8195     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
8201     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8204     doc.ClearSelection2 True
8205     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8206     Set feature = InsertComponent("P01a", "block", transform, True)
8207     Remember "0", feature
8208     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8211     doc.ClearSelection2 True
8212     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8213     Set feature = InsertComponent("P02a", "ring", transform, False)
8214     Remember "1", feature
8215     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
8216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8218     doc.ClearSelection2 True
8219     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
8221     feature.Visible = 0
8222     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
8228     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8231     doc.ClearSelection2 True
8232     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8233     Set feature = InsertComponent("P01a", "block", transform, True)
8234     Remember "0", feature
8235     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8238     doc.ClearSelection2 True
8239     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8240     Set feature = InsertComponent("P02a", "ring", transform, False)
8241     Remember "1", feature
8242     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
8243     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8245     doc.ClearSelection2 True
8246     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
8248     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
8249     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
8255     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8256     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8258     doc.ClearSelection2 True
8259     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8260     Set feature = InsertComponent("P01a", "block", transform, True)
8261     Remember "0", feature
8262     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8263     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8265     doc.ClearSelection2 True
8266     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8267     Set feature = InsertComponent("P02a", "ring", transform, False)
8268     Remember "1", feature
8269     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8272     doc.ClearSelection2 True
8273     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8275     doc.ClearSelection2 True
8276     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8277     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8278     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8279     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
8285     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8286     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8288     doc.ClearSelection2 True
8289     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8290     Set feature = InsertComponent("P01a", "block", transform, True)
8291     Remember "0", feature
8292     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8293     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8295     doc.ClearSelection2 True
8296     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8297     Set feature = InsertComponent("P02a", "ring", transform, False)
8298     Remember "1", feature
8299     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8302     doc.ClearSelection2 True
8303     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8305     doc.ClearSelection2 True
8306     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8307     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8308     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8309     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
8315     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8318     doc.ClearSelection2 True
8319     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8320     Set feature = InsertComponent("P01a", "block", transform, True)
8321     Remember "0", feature
8322     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8323     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8325     doc.ClearSelection2 True
8326     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8327     Set feature = InsertComponent("P02a", "ring", transform, False)
8328     Remember "1", feature
8329     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8330     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8332     doc.ClearSelection2 True
8333     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8335     doc.ClearSelection2 True
8336     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8337     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8338     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8339     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8345     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8346     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8348     doc.ClearSelection2 True
8349     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8350     Set feature = InsertComponent("P01a", "block", transform, True)
8351     Remember "0", feature
8352     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8353     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8355     doc.ClearSelection2 True
8356     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8357     Set feature = InsertComponent("P02a", "ring", transform, False)
8358     Remember "1", feature
8359     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8362     doc.ClearSelection2 True
8363     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8365     doc.ClearSelection2 True
8366     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8367     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8368     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8369     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8375     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8378     doc.ClearSelection2 True
8379     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8380     Set feature = InsertComponent("P01a", "block", transform, True)
8381     Remember "0", feature
8382     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8385     doc.ClearSelection2 True
8386     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8387     Set feature = InsertComponent("P02a", "ring", transform, False)
8388     Remember "1", feature
8389     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8392     doc.ClearSelection2 True
8393     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8395     doc.ClearSelection2 True
8396     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8397     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8398     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8399     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
8405     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8406     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8408     doc.ClearSelection2 True
8409     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8410     Set feature = InsertComponent("P01a", "block", transform, True)
8411     Remember "0", feature
8412     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8413     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8415     doc.ClearSelection2 True
8416     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8417     Set feature = InsertComponent("P02a", "ring", transform, False)
8418     Remember "1", feature
8419     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8422     doc.ClearSelection2 True
8423     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8425     doc.ClearSelection2 True
8426     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8427     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8428     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
8429     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
8435     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8438     doc.ClearSelection2 True
8439     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8440     Set feature = InsertComponent("P03a", "P03a", transform, True)
8441     Remember "0", feature
8442     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8443     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8445     doc.ClearSelection2 True
8446     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8447     Set feature = InsertComponent("P16a", "P16a", transform, False)
8448     Remember "1", feature
8449     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8452     doc.ClearSelection2 True
8453     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8455     doc.ClearSelection2 True
8456     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8457     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8458     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8459     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8461     doc.ClearSelection2 True
8462     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8463     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8464     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8465     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
8471     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8474     doc.ClearSelection2 True
8475     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8476     Set feature = InsertComponent("P03a", "P03a", transform, True)
8477     Remember "0", feature
8478     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8481     doc.ClearSelection2 True
8482     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8483     Set feature = InsertComponent("P16a", "P16a", transform, False)
8484     Remember "1", feature
8485     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8486     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8488     doc.ClearSelection2 True
8489     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8491     doc.ClearSelection2 True
8492     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8493     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8494     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8495     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8497     doc.ClearSelection2 True
8498     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8499     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8500     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8501     Remember "2", feature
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
8513     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8516     doc.ClearSelection2 True
8517     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8518     Set feature = InsertComponent("P01a", "P01a", transform, True)
8519     Remember "0", feature
8520     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8521     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8523     doc.ClearSelection2 True
8524     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8525     Set feature = InsertComponent("P16a", "P16a", transform, False)
8526     Remember "1", feature
8527     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8530     doc.ClearSelection2 True
8531     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8532     tangentTry = 0
8533     tangentAlign = 1
8534     tangentLog = ""
8535     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8537         doc.ClearSelection2 True
8538         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8539         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8540         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8541         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
8542         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8543         If tangentOk Then Exit Do
8544         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
8545         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8547         doc.EditUndo2 1
8548         tangentAlign = 1 - tangentAlign
8549         tangentTry = tangentTry + 1
    Loop
8551     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8552     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8553     Remember "2", feature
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
8565     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8566     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8568     doc.ClearSelection2 True
8569     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8570     Set feature = InsertComponent("P01a", "P01a", transform, True)
8571     Remember "0", feature
8572     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8573     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8575     doc.ClearSelection2 True
8576     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8577     Set feature = InsertComponent("P16a", "P16a", transform, False)
8578     Remember "1", feature
8579     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8580     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8582     doc.ClearSelection2 True
8583     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8584     tangentTry = 0
8585     tangentAlign = 0
8586     tangentLog = ""
8587     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8589         doc.ClearSelection2 True
8590         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8591         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8592         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8593         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
8594         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8595         If tangentOk Then Exit Do
8596         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
8597         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8599         doc.EditUndo2 1
8600         tangentAlign = 1 - tangentAlign
8601         tangentTry = tangentTry + 1
    Loop
8603     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8604     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8605     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8614     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8615     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8617     doc.ClearSelection2 True
8618     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8619     Set feature = InsertComponent("P01a", "block", transform, True)
8620     Remember "0", feature
8621     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8624     doc.ClearSelection2 True
8625     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8626     Set feature = InsertComponent("P02a", "ring", transform, False)
8627     Remember "1", feature
8628     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8629     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8631     doc.ClearSelection2 True
8632     Set axis1 = WorldAxis(1, 0, 0)
8633     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8635     doc.ClearSelection2 True
8636     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8638     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8640     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8642     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8644     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8646     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8648     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8649     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8658     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8659     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8661     doc.ClearSelection2 True
8662     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8663     Set feature = InsertComponent("P01a", "block", transform, True)
8664     Remember "0", feature
8665     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8668     doc.ClearSelection2 True
8669     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8670     Set feature = InsertComponent("P02a", "ring", transform, False)
8671     Remember "1", feature
8672     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8673     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8675     doc.ClearSelection2 True
8676     Set axis1 = WorldAxis(1, 0, 0)
8677     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8679     doc.ClearSelection2 True
8680     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8682     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8684     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8686     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8688     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8690     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8692     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8693     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
8699     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8700     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8702     doc.ClearSelection2 True
8703     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8704     Set feature = InsertComponent("P01a", "block", transform, True)
8705     Remember "0", feature
8706     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8709     doc.ClearSelection2 True
8710     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8711     Set feature = InsertComponent("P02a", "ring", transform, False)
8712     Remember "1", feature
8713     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8714     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8716     doc.ClearSelection2 True
8717     AddConfigurationState "second", Array("ring"), "master"
8718     Set feature = lastFeature
8719     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
8725     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8726     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8728     doc.ClearSelection2 True
8729     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8730     Set feature = InsertComponent("P01a", "block", transform, True)
8731     Remember "0", feature
8732     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8733     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8735     doc.ClearSelection2 True
8736     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8737     Set feature = InsertComponent("P02a", "ring", transform, False)
8738     Remember "1", feature
8739     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8740     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8742     doc.ClearSelection2 True
8743     AddConfigurationState "second", Array("ring"), "second"
8744     Set feature = lastFeature
8745     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
8751     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8754     doc.ClearSelection2 True
8755     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8756     Set feature = InsertComponent("P01a", "block", transform, True)
8757     Remember "0", feature
8758     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8761     doc.ClearSelection2 True
8762     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8763     Set feature = InsertComponent("P02a", "ring", transform, False)
8764     Remember "1", feature
8765     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8768     doc.ClearSelection2 True
8769     AddDisplayStateState "View1", Array("ring"), "Default"
8770     Set feature = lastFeature
8771     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
8777     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8778     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8780     doc.ClearSelection2 True
8781     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8782     Set feature = InsertComponent("P01a", "block", transform, True)
8783     Remember "0", feature
8784     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8787     doc.ClearSelection2 True
8788     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8789     Set feature = InsertComponent("P02a", "ring", transform, False)
8790     Remember "1", feature
8791     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8794     doc.ClearSelection2 True
8795     AddDisplayStateState "View1", Array("ring"), "View1"
8796     Set feature = lastFeature
8797     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
8804     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8807     doc.ClearSelection2 True
8808     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8809     Set feature = InsertComponent("P01a", "block", transform, True)
8810     Remember "0", feature
8811     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8814     doc.ClearSelection2 True
8815     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8816     Set feature = InsertComponent("P02a", "ring", transform, False)
8817     Remember "1", feature
8818     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
8819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8821     doc.ClearSelection2 True
8822     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8824     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8826     doc.GraphicsRedraw2
8827     Set feature = lastFeature
8828     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
8835     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8838     doc.ClearSelection2 True
8839     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8840     Set feature = InsertComponent("P01a", "block", transform, True)
8841     Remember "0", feature
8842     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8845     doc.ClearSelection2 True
8846     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8847     Set feature = InsertComponent("P02a", "ring", transform, False)
8848     Remember "1", feature
8849     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
8850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8852     doc.ClearSelection2 True
8853     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8855     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8857     doc.GraphicsRedraw2
8858     Set feature = lastFeature
8859     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8866     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
8867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8869     doc.ClearSelection2 True
8870     StartSketch "XZ", Nothing, 0.0#
8871     p = LocalPoint(0.0#, 0.0#, 0.0#)
8872     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
8873     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8875     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
8876     EndEntity
8877     Require segment, "Sketch entity creation failed"
8878     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8880     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8882     doc.SketchManager.InsertSketch True
8883     Set feature = NewestFeature()
8884     Remember "axis_circle", feature
8885     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
8886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8888     doc.ClearSelection2 True
8889     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
8890     Remember "curve", feature
8891     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
8892     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8894     doc.ClearSelection2 True
8895     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
8896     Remember "profile_plane", feature
8897     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
8898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8900     doc.ClearSelection2 True
8901     StartSketchOnFeature Ref("profile_plane")
8902     p = LocalPoint(0.01#, 0.0#, 0.0#)
8903     ProfileCentre p
8904     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
8905     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8907     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
8908     EndEntity
8909     Require segment, "Sketch entity creation failed"
8910     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
8911     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
8913     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8915     doc.SketchManager.InsertSketch True
8916     Set feature = NewestFeature()
8917     Remember "profile", feature
8918     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
8919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8921     doc.ClearSelection2 True
8922     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8924     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8925     Set feature = Ref("curve")
8926     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8928     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8929     Remember "4", feature
End Sub

Private Sub Build98()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
8936     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
8937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8939     doc.ClearSelection2 True
8940     StartSketch "XZ", Nothing, 0.0#
8941     p = LocalPoint(0.0#, 0.0#, 0.0#)
8942     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
8943     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8945     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
8946     EndEntity
8947     Require segment, "Sketch entity creation failed"
8948     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8950     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8952     doc.SketchManager.InsertSketch True
8953     Set feature = NewestFeature()
8954     Remember "axis_circle", feature
8955     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": true, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
8956     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8958     doc.ClearSelection2 True
8959     Set feature = BuildHelix(Ref("axis_circle"), 0, True, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
8960     Remember "curve", feature
8961     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
8962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8964     doc.ClearSelection2 True
8965     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
8966     Remember "profile_plane", feature
8967     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
8968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8970     doc.ClearSelection2 True
8971     StartSketchOnFeature Ref("profile_plane")
8972     p = LocalPoint(0.01#, 0.0#, 0.0#)
8973     ProfileCentre p
8974     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
8975     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
8977     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
8978     EndEntity
8979     Require segment, "Sketch entity creation failed"
8980     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
8981     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
8983     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8985     doc.SketchManager.InsertSketch True
8986     Set feature = NewestFeature()
8987     Remember "profile", feature
8988     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
8989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8991     doc.ClearSelection2 True
8992     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8994     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
8995     Set feature = Ref("curve")
8996     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
8998     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
8999     Remember "4", feature
End Sub

Private Sub Build99()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9006     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9007     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9009     doc.ClearSelection2 True
9010     StartSketch "XZ", Nothing, 0.0#
9011     p = LocalPoint(0.0#, 0.0#, 0.0#)
9012     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9013     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9015     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9016     EndEntity
9017     Require segment, "Sketch entity creation failed"
9018     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9020     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9022     doc.SketchManager.InsertSketch True
9023     Set feature = NewestFeature()
9024     Remember "axis_circle", feature
9025     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""counterclockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9028     doc.ClearSelection2 True
9029     Set feature = BuildHelix(Ref("axis_circle"), 0, False, False, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9030     Remember "curve", feature
9031     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9032     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9034     doc.ClearSelection2 True
9035     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9036     Remember "profile_plane", feature
9037     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9040     doc.ClearSelection2 True
9041     StartSketchOnFeature Ref("profile_plane")
9042     p = LocalPoint(0.01#, 0.0#, 0.0#)
9043     ProfileCentre p
9044     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9045     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9047     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9048     EndEntity
9049     Require segment, "Sketch entity creation failed"
9050     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9051     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9053     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9055     doc.SketchManager.InsertSketch True
9056     Set feature = NewestFeature()
9057     Remember "profile", feature
9058     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9061     doc.ClearSelection2 True
9062     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9064     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9065     Set feature = Ref("curve")
9066     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9068     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9069     Remember "4", feature
End Sub

Private Sub Build100()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9076     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9079     doc.ClearSelection2 True
9080     StartSketch "XZ", Nothing, 0.0#
9081     p = LocalPoint(0.0#, 0.0#, 0.0#)
9082     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9083     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9085     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9086     EndEntity
9087     Require segment, "Sketch entity creation failed"
9088     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9090     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9092     doc.SketchManager.InsertSketch True
9093     Set feature = NewestFeature()
9094     Remember "axis_circle", feature
9095     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_revolution"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9098     doc.ClearSelection2 True
9099     Set feature = BuildHelix(Ref("axis_circle"), 1, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9100     Remember "curve", feature
9101     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9104     doc.ClearSelection2 True
9105     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9106     Remember "profile_plane", feature
9107     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9110     doc.ClearSelection2 True
9111     StartSketchOnFeature Ref("profile_plane")
9112     p = LocalPoint(0.01#, 0.0#, 0.0#)
9113     ProfileCentre p
9114     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9115     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9117     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9118     EndEntity
9119     Require segment, "Sketch entity creation failed"
9120     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9121     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9123     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9125     doc.SketchManager.InsertSketch True
9126     Set feature = NewestFeature()
9127     Remember "profile", feature
9128     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9131     doc.ClearSelection2 True
9132     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9134     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9135     Set feature = Ref("curve")
9136     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9138     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9139     Remember "4", feature
End Sub

Private Sub Build101()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9146     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9149     doc.ClearSelection2 True
9150     StartSketch "XZ", Nothing, 0.0#
9151     p = LocalPoint(0.0#, 0.0#, 0.0#)
9152     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9153     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9155     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9156     EndEntity
9157     Require segment, "Sketch entity creation failed"
9158     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9160     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9162     doc.SketchManager.InsertSketch True
9163     Set feature = NewestFeature()
9164     Remember "axis_circle", feature
9165     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""height_pitch"", ""direction"": ""clockwise"", ""height"": 20, ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9166     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9168     doc.ClearSelection2 True
9169     Set feature = BuildHelix(Ref("axis_circle"), 2, False, True, False, False, 0.02#, 0.005#, 4.0#, 0.0#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9170     Remember "curve", feature
9171     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9172     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9174     doc.ClearSelection2 True
9175     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9176     Remember "profile_plane", feature
9177     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9180     doc.ClearSelection2 True
9181     StartSketchOnFeature Ref("profile_plane")
9182     p = LocalPoint(0.01#, 0.0#, 0.0#)
9183     ProfileCentre p
9184     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9185     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9187     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9188     EndEntity
9189     Require segment, "Sketch entity creation failed"
9190     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9191     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9193     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9195     doc.SketchManager.InsertSketch True
9196     Set feature = NewestFeature()
9197     Remember "profile", feature
9198     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9201     doc.ClearSelection2 True
9202     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9204     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9205     Set feature = Ref("curve")
9206     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9208     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9209     Remember "4", feature
End Sub

Private Sub Build102()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9216     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9219     doc.ClearSelection2 True
9220     StartSketch "XZ", Nothing, 0.0#
9221     p = LocalPoint(0.0#, 0.0#, 0.0#)
9222     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9223     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9225     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9226     EndEntity
9227     Require segment, "Sketch entity creation failed"
9228     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9230     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9232     doc.SketchManager.InsertSketch True
9233     Set feature = NewestFeature()
9234     Remember "axis_circle", feature
9235     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""spiral"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9236     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9238     doc.ClearSelection2 True
9239     Set feature = BuildHelix(Ref("axis_circle"), 3, False, True, False, False, 0.0#, 0.005#, 4.0#, 0.0#, 0.0#, Array(-1.0#, 0.005#, 4.0#), "spiral curve")
9240     Remember "curve", feature
9241     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9242     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9244     doc.ClearSelection2 True
9245     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9246     Remember "profile_plane", feature
9247     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9250     doc.ClearSelection2 True
9251     StartSketchOnFeature Ref("profile_plane")
9252     p = LocalPoint(0.01#, 0.0#, 0.0#)
9253     ProfileCentre p
9254     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9255     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9257     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9258     EndEntity
9259     Require segment, "Sketch entity creation failed"
9260     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9261     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9263     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9265     doc.SketchManager.InsertSketch True
9266     Set feature = NewestFeature()
9267     Remember "profile", feature
9268     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9271     doc.ClearSelection2 True
9272     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9274     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9275     Set feature = Ref("curve")
9276     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9278     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9279     Remember "4", feature
End Sub

Private Sub Build103()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9286     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9287     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9289     doc.ClearSelection2 True
9290     StartSketch "XZ", Nothing, 0.0#
9291     p = LocalPoint(0.0#, 0.0#, 0.0#)
9292     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9293     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9295     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9296     EndEntity
9297     Require segment, "Sketch entity creation failed"
9298     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9300     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9302     doc.SketchManager.InsertSketch True
9303     Set feature = NewestFeature()
9304     Remember "axis_circle", feature
9305     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""pitch_revolution"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""pitch"": 5, ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0, ""taper"": ""outward"", ""taper_angle"": 10}, ""type"": ""app_specific""}"
9306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9308     doc.ClearSelection2 True
9309     Set feature = BuildHelix(Ref("axis_circle"), 0, False, True, True, True, 0.02#, 0.005#, 4.0#, 0.17453292519943295#, 0.0#, Array(0.02#, 0.005#, 4.0#), "helix curve")
9310     Remember "curve", feature
9311     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9312     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9314     doc.ClearSelection2 True
9315     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9316     Remember "profile_plane", feature
9317     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9318     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9320     doc.ClearSelection2 True
9321     StartSketchOnFeature Ref("profile_plane")
9322     p = LocalPoint(0.01#, 0.0#, 0.0#)
9323     ProfileCentre p
9324     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9325     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9327     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9328     EndEntity
9329     Require segment, "Sketch entity creation failed"
9330     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9331     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9333     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9335     doc.SketchManager.InsertSketch True
9336     Set feature = NewestFeature()
9337     Remember "profile", feature
9338     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9339     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9341     doc.ClearSelection2 True
9342     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9344     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9345     Set feature = Ref("curve")
9346     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9348     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9349     Remember "4", feature
End Sub

Private Sub Build104()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
9356     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 10, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""axis_circle"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9359     doc.ClearSelection2 True
9360     StartSketch "XZ", Nothing, 0.0#
9361     p = LocalPoint(0.0#, 0.0#, 0.0#)
9362     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.01#)
9363     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9365     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.01#)
9366     EndEntity
9367     Require segment, "Sketch entity creation failed"
9368     Dimension segment, 0.02#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9370     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9372     doc.SketchManager.InsertSketch True
9373     Set feature = NewestFeature()
9374     Remember "axis_circle", feature
9375     apiInputs = "op=1 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""helix_spiral"", ""params"": {""axis"": ""Y"", ""defined_by"": ""variable_pitch"", ""direction"": ""clockwise"", ""kind"": ""helix"", ""name"": ""curve"", ""regions"": [{""diameter"": 20, ""pitch"": 5, ""revolutions"": 0}, {""diameter"": 20, ""pitch"": 8, ""revolutions"": 4}], ""reverse"": false, ""revolutions"": 4, ""sketch"": ""axis_circle"", ""start_angle"": 0}, ""type"": ""app_specific""}"
9376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9378     doc.ClearSelection2 True
9379     Set feature = BuildVariableHelix(Ref("axis_circle"), False, True, 0.0#, Array(0.0#, 0.005#, 0.02#, 4.0#, 0.008#, 0.02#), "helix curve")
9380     Remember "curve", feature
9381     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""plane_normal_to_curve"", ""params"": {""at"": ""start"", ""curve"": ""curve"", ""name"": ""profile_plane"", ""start_point"": [10, 0, 0]}, ""type"": ""app_specific""}"
9382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9384     doc.ClearSelection2 True
9385     Set feature = PlaneNormalToCurve(Ref("curve"), 0.01#, 0.0#, 0.0#)
9386     Remember "profile_plane", feature
9387     apiInputs = "op=3 inputs(mm)={""dims"": true, ""entities"": [{""c"": [10, 0, 0], ""r"": 1, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""on_plane"": ""profile_plane"", ""pierce"": ""curve"", ""plane"": {""normal"": ""Z"", ""origin"": [10, 0, 0]}, ""type"": ""sketch""}"
9388     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9390     doc.ClearSelection2 True
9391     StartSketchOnFeature Ref("profile_plane")
9392     p = LocalPoint(0.01#, 0.0#, 0.0#)
9393     ProfileCentre p
9394     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.001#)
9395     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
9397     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.001#)
9398     EndEntity
9399     Require segment, "Sketch entity creation failed"
9400     Dimension segment, 0.002#, p(0) + 0.01, p(1) + 0.01, p(2)
9401     PierceCircle segment, Ref("curve")
    stepLabel = currentIdentity & ": ClearSelection2"
9403     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9405     doc.SketchManager.InsertSketch True
9406     Set feature = NewestFeature()
9407     Remember "profile", feature
9408     apiInputs = "op=4 inputs(mm)={""kind"": ""sweep"", ""path"": ""curve"", ""profile"": ""profile"", ""type"": ""sweep""}"
9409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9411     doc.ClearSelection2 True
9412     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9414     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
9415     Set feature = Ref("curve")
9416     SelectFeature feature, True, 4, "Sweep path", "REFERENCECURVES"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
9418     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
9419     Remember "4", feature
End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
9428     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
9429     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9431     doc.ClearSelection2 True
9432     StartSketch "XZ", Nothing, 0.0#
9433     p = LocalPoint(0.0#, 0.0#, 0.0#)
9434     q = LocalPoint(0.04#, 0.0#, 0.0#)
9435     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9436     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9438     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9439     EndEntity
9440     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9442     segment.ConstructionGeometry = False
9443     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9444     p = LocalPoint(0.04#, 0.0#, 0.0#)
9445     q = LocalPoint(0.04#, 0.0#, 0.005#)
9446     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9447     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9449     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9450     EndEntity
9451     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9453     segment.ConstructionGeometry = False
9454     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9455     p = LocalPoint(0.04#, 0.0#, 0.005#)
9456     q = LocalPoint(0.005#, 0.0#, 0.005#)
9457     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9458     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9460     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9461     EndEntity
9462     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9464     segment.ConstructionGeometry = False
9465     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9466     p = LocalPoint(0.005#, 0.0#, 0.005#)
9467     q = LocalPoint(0.005#, 0.0#, 0.03#)
9468     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9469     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9471     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9472     EndEntity
9473     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9475     segment.ConstructionGeometry = False
9476     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9477     p = LocalPoint(0.005#, 0.0#, 0.03#)
9478     q = LocalPoint(0.0#, 0.0#, 0.03#)
9479     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9480     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9482     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9483     EndEntity
9484     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9486     segment.ConstructionGeometry = False
9487     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
9488     p = LocalPoint(0.0#, 0.0#, 0.03#)
9489     q = LocalPoint(0.0#, 0.0#, 0.0#)
9490     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
9491     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
9493     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
9494     EndEntity
9495     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
9497     segment.ConstructionGeometry = False
9498     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
9500     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
9502     doc.SketchManager.InsertSketch True
9503     Set feature = NewestFeature()
9504     Remember "0", feature
9505     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
9506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9508     doc.ClearSelection2 True
9509     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
9511     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
9513     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
9514     Remember "1", feature
9515     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
9516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9518     doc.ClearSelection2 True
9519     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
9520     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
9522     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
9523     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
9528     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
9529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
9531     doc.ClearSelection2 True
9532     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
9533     Set feature = doc
9534     Remember "0", feature
End Sub
