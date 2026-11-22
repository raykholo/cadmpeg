Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.22.6 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.22.6"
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
114     On Error GoTo Fatal
115     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
117     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
119     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
120     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
122     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
124     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
125     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
127     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
129     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
130     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
132     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
134     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
135     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
137     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
139     revision = app.RevisionNumber()
140     pieces = Split(revision, ".")
141     swMajor = CLng(pieces(0))
142     version = CStr(CLng(pieces(0)) + 1992)
143     build = "0"
144     If UBound(pieces) > 0 Then
145         build = pieces(1)
146         For i = 2 To UBound(pieces)
147             build = build & "-" & pieces(i)
        Next i
    End If
150     target = OUTPUT_FOLDER
151     Set fs = CreateObject("Scripting.FileSystemObject")
152     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
155         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
157         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
    ' Always a NEW folder: FixtureBuilder-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
160     root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": BuildPath"
162     folder = fs.BuildPath(target, root)
163     attempt = 1
    stepLabel = currentIdentity & ": FolderExists"
165     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
166         attempt = attempt + 1
167         root = "FixtureBuilder-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": BuildPath"
169         folder = fs.BuildPath(target, root)
    Loop
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
172     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
174     oldStep = app.GetUserPreferenceIntegerValue(78)
175     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
177     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
178     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
180     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
181     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; output folder " & folder
182     For i = 0 To 107 - 1
183         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
185     Set shellApp = CreateObject("WScript.Shell")
186     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
190     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
191     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
192     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
195     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
196     On Error Resume Next
197     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
198     Resume Cleanup
Cleanup:
200     On Error Resume Next
201     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
203     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
204     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
205     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
207     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
208     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
209     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
211     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
212     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
213     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
215     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
216     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
217     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
219     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
220     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
221     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
231     On Error GoTo Failed
232     Set doc = Nothing
233     Set loadedDocs = Nothing
234     started = Timer
235     identity = DesignId(index)
236     currentIdentity = identity
237     Set mitigations = CreateObject("Scripting.Dictionary")
238     Set primaryFailures = CreateObject("Scripting.Dictionary")
239     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
240     matrixLogged = False
241     drivenCount = 0
242     Set widthDimension = Nothing
243     apiInputs = "": callInputs = ""
244     stepLabel = identity & ": preflight"
245     status = "failed"
246     files = "[]"
247     currentFolder = folder
248     message = Unsupported(index)
249     If Len(message) = 0 Then message = MissingDependency(index, folder)
250     If Len(message) = 0 Then message = VersionGate(index, major)
251     If major < 26 Then message = "needs SolidWorks 2018+"
252     If Len(message) > 0 Then
253         status = "not_scripted"
254         GoTo Finished
    End If
256     Set refs = CreateObject("Scripting.Dictionary")
257     Set components = CreateObject("Scripting.Dictionary")
258     Set stateChecks = New Collection
259     Set loadedDocs = New Collection
260     Set lastFeature = Nothing
261     If IsDrawing(index) Then
262         template = ResolveTemplate("drawing")
        ' The model is opened first, so the new drawing is the active document afterwards.
264         stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": OpenDoc6"
266         Set model = app.OpenDoc6(folder & "\" & DrawingModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent, "", modelErrors, modelWarnings)
267         If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
268         Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": Add"
270         loadedDocs.Add model.GetTitle()
    Else
272         template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    End If
    stepLabel = currentIdentity & ": NewDocument"
275     Set doc = app.NewDocument(template, 0, 0#, 0#)
276     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": GetFileName"
278     If IsDrawing(index) Then AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & CreateObject("Scripting.FileSystemObject").GetFileName(template)
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
280     oldFeatureErrors = doc.ShowFeatureErrorDialog
281     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
283     doc.ShowFeatureErrorDialog = False
284     BuildDesign index
285     If Not IsDrawing(index) Then
    stepLabel = currentIdentity & ": EditRebuild3"
287         If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    End If
289     VerifyEquations
290     If Not IsAssembly(index) And Not IsDrawing(index) Then VerifyDesign index
291     Set fs = CreateObject("Scripting.FileSystemObject")
292     native = identity & IIf(IsDrawing(index), ".slddrw", IIf(IsAssembly(index), ".sldasm", ".sldprt"))
293     stepFile = identity & IIf(IsDrawing(index), ".dxf", ".step")
294     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
296     SaveFile fs.BuildPath(folder, native)
297     If IsDrawing(index) Then
298         stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": BuildPath"
300         ExportDrawing fs.BuildPath(folder, stepFile)
    Else
302         BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
304         SaveFile fs.BuildPath(folder, stepFile)
    End If
    stepLabel = currentIdentity & ": Count"
307     If stateChecks.Count > 0 Then
        ' Close the assembly, reopen the saved file and read its states back.
309         stepLabel = identity & ": saved-file check"
    stepLabel = currentIdentity & ": CloseDoc"
311         app.CloseDoc doc.GetTitle()
312         Set doc = Nothing
    stepLabel = currentIdentity & ": BuildPath"
314         AppendLog folder, currentIdentity, "saved-file check", 0, 0, CheckSavedStates(fs.BuildPath(folder, native))
    End If
316     status = "ok"
317     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
318     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
321     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
322     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
323     status = "failed"
324     files = "[]"
325     Resume Finished
Finished:
327     On Error GoTo ReportFailed
328     priorRows = resultRows
329     If Len(priorRows) > 0 Then priorRows = priorRows & ","
330     GoSub PersistRow
331     On Error GoTo CleanupFailed
332     EndEntity
333     If status <> "ok" Then
334         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
336         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
338         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
340         If fs.FileExists(fs.BuildPath(folder, identity & ".slddrw")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".slddrw")
    stepLabel = currentIdentity & ": FileExists"
342         If fs.FileExists(fs.BuildPath(folder, identity & ".dxf")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".dxf")
    stepLabel = currentIdentity & ": FileExists"
344         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
346     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
348         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
350         app.CloseDoc doc.GetTitle()
    End If
352     Set doc = Nothing
353     If Not loadedDocs Is Nothing Then
354         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
356             app.CloseDoc CStr(title)
        Next title
    End If
359     Set loadedDocs = Nothing
360     On Error GoTo ReportFailed
361     GoSub PersistRow
362     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
363     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
366     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
367     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
368     status = "failed"
369     files = "[]"
370     GoSub PersistRow
371     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
374     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
376     elapsed = Timer - started
377     If elapsed < 0 Then elapsed = elapsed + 86400#
378     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
382     resultRows = priorRows & resultRow
383     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
384     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
390     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
391     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
396     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
398     TryTopologySelect = topology.Select4(appendSelection, data)
399     Exit Function
Failed:
401     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
406     If swMajor < 34 And Not always Then Exit Sub
407     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
408     mitigations(itemName) = mitigations(itemName) + 1
409     If primaryFailed Then
410         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
411         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
412         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
418     For Each itemName In mitigations.Keys
419         If Len(entries) > 0 Then entries = entries & " "
420         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
421         If primaryFailures.Exists(itemName) Then
422             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
425     If Len(entries) = 0 Then entries = "none"
426     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
431     For Each itemName In mitigations.Keys
432         If Len(entries) > 0 Then entries = entries & ","
433         counts = "{""count"":" & CStr(mitigations(itemName))
434         If primaryFailures.Exists(itemName) Then
435             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
437         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
439     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
444     channel = FreeFile
445     Open folder & "\FixtureBuilder.log" For Append As #channel
446     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
449     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
454     Set fs = CreateObject("Scripting.FileSystemObject")
455     If Len(tried) > 0 Then tried = tried & "; "
456     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
458     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
465     Set fs = CreateObject("Scripting.FileSystemObject")
466     Select Case kind
        Case "part"
468             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
470             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
472             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
474     If Len(override) > 0 Then
475         candidate = TryTemplate(override, tried)
476         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
479     defaultTemplate = app.GetUserPreferenceStringValue(preference)
480     If Len(defaultTemplate) > 0 Then
481         candidate = TryTemplate(defaultTemplate, tried)
482         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
485     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
487     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
489     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
491     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
493     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
495     extension = fs.GetExtensionName(filename)
496     For Each folder In Split(folders, ";")
497         folder = Trim$(CStr(folder))
498         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
500             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
501             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
503             match = fs.BuildPath(folder, "*." & extension)
504             If Len(tried) > 0 Then tried = tried & "; "
505             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
507             If fs.FolderExists(folder) Then
508                 match = Dir$(match)
509                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
511                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
512                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
513                     match = Dir$()
                Loop
            End If
        End If
    Next folder
518     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
522     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
528     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
529     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
535     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
537     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
539     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
541     Set manager = doc.Extension.CustomPropertyManager("")
542     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
544         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
546         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
549     configs = doc.GetConfigurationNames()
550     If Not IsEmpty(configs) Then
551         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
553             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
554             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
556                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
558                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
566     text = Replace(text, "\", "\\")
567     text = Replace(text, Chr$(34), "\" & Chr$(34))
568     text = Replace(text, vbCr, "\r")
569     text = Replace(text, vbLf, "\n")
570     text = Replace(text, vbTab, "\t")
571     For code = 0 To 31
572         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
574     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
579     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
580     Set regex = CreateObject("VBScript.RegExp")
581     regex.Global = True
582     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
583     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
588     Set stream = CreateObject("ADODB.Stream")
589     stream.Type = 2
590     stream.Charset = "utf-8"
591     stream.Open
592     stream.WriteText text
593     stream.Position = 0
594     stream.Type = 1
595     stream.Position = 3
596     Set binaryStream = CreateObject("ADODB.Stream")
597     binaryStream.Type = 1
598     binaryStream.Open
599     stream.CopyTo binaryStream
600     binaryStream.SaveToFile path, 2
601     binaryStream.Close
602     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
606     If itemName = "last" Then
607         Set Ref = lastFeature
    Else
609         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
614     Require feature, "Feature API returned no feature"
615     Set lastFeature = feature
616     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
618     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
622     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
626     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
632     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
634     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
636     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": View"
639     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": SketchSegment"
641     If TypeOf entity Is SldWorks.SketchSegment Then
642         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
644         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
646         Set topology = entity
647         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
651             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
652             selected = TryTopologySelect(topology, appendSelection, data)
653             afterSelect = before
654             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
656                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
657                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
658                 If Select4Grew(appendSelection, before, afterSelect) Then
659                     RecordMitigation "select4-false-but-selected", True
660                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
661                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
666             selected = topology.Select4(appendSelection, data)
        End If
668         If Not selected Then
669             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
670             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
672             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
673                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
675             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
683     If appendSelection Then
684         Select4Grew = (after = before + 1)
    Else
686         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
695     If Not appendSelection Then Exit Function
696     RecordMitigation "multiselect2-append-count", True
697     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
698     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
699     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
700     If after <> before + 1 Then Exit Function
701     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
702     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
708     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
709     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
710     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
711     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
718     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
720     bodies = PartDocument(doc).GetBodies2(0, False)
721     If Not IsEmpty(bodies) Then
722         For Each body In bodies
723             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
725                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
728                 entities = body.GetEdges()
            End If
730             If Not IsEmpty(entities) Then
731                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
733                     closeFlag = entity.GetClosestPointOn(x, y, z)
734                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
735                     matches = False
736                     If distance <= 0.0000001 ^ 2 Then
737                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
739                             normal = entity.Normal
740                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
743                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
745                             tangent = curve.Evaluate2(closeFlag(3), 1)
746                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
747                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
750                     If matches Then
751                         count = count + 1
752                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
758     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
764     doc.ClearSelection2 True
765     If Not face Is Nothing Then
766         sketchPlane = "face"
767         Pick face, False, 0
    Else
769         sketchPlane = plane
770         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
772         Set feature = doc.FirstFeature()
773         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
775             If feature.GetTypeName2() = "RefPlane" Then
776                 If count = wanted Then Exit Do
777                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
780             Set feature = feature.GetNextFeature()
        Loop
782         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
784         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
785         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
787             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
788             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
790             doc.ClearSelection2 True
791             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
793             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
797     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
799     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
804     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
806     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
807     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
808     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
810     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
812     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
813     Require active, "Assembly activation failed"
814     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
816     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
817     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
819     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
820     Set components(itemName) = component
821     Ground component, grounded
822     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
827     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
829     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
830     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
832         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
835         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
841     Set assemblyDoc = doc
842     On Error GoTo Failed
843     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
845     Set doc = component.GetModelDoc2()
846     Require doc, "Component model is not loaded"
847     Set entity = Geom(kind, x, y, z, nx, ny, nz)
848     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
850     Set ComponentGeom = component.GetCorrespondingEntity(entity)
851     Require ComponentGeom, "Component entity mapping failed"
852     Exit Function
Failed:
854     message = "(line " & CStr(Erl) & "): " & Err.Description
855     Set doc = assemblyDoc
856     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long, kept As Long, retried As String
    stepLabel = currentIdentity & ": AddMate5"
862     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
863     If errors = swAddMateError_ErrorUknown And kind = swMateDISTANCE Then
        ' Round 8 (field, 34.4.0, A05b): a distance mate with DistUpper = DistLower = the distance came back as
        ' swAddMateError_ErrorUknown (0). Those two arguments are the limits of a limit-distance mate; for a plain
        ' distance mate they are 0. Once more with the limits 0, the same selections, alignment and flip.
867         RecordMitigation "distance-mate-no-limits", True, True
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
869         kept = doc.SelectionManager.GetSelectedObjectCount2(-1)
870         If kept <> 2 Then Err.Raise 5, , "SolidWorks AddMate5 error 0 (distance mate) and the failed call left " & CStr(kept) & " objects selected, not 2; no retry with limits 0: arguments " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
871         retried = "; the same call with DistUpper = DistLower = 0 was tried after error 0 for " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower))
872         upper = 0#
873         lower = 0#
    stepLabel = currentIdentity & ": AddMate5"
875         Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
876         If errors = swAddMateError_NoError Then fallbackSuccesses("distance-mate-no-limits") = fallbackSuccesses("distance-mate-no-limits") + 1
    End If
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
879     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors) & " (arguments (Type, Align, Flip, Dist, DistUpper, DistLower, GearNum, GearDen, Angle, AngleUpper, AngleLower, ForPositioning, LockRotation, WidthType) = " & NumberList(Array(kind, alignment, IIf(flip, 1, 0), distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, IIf(positioning, 1, 0), IIf(lockRotation, 1, 0), widthValue)) & "; " & callInputs & SelectionSummary() & retried & ")"
880     Require CreateMate, "Mate API returned no mate"
End Function

Private Function CylinderFace(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    ' A cylinder's IFace2.Normal is not one vector: match by the radial direction at the point
    ' (ISurface.CylinderParams: origin xyz, axis xyz, radius), ignoring the sense of the face.
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, params As Variant, surface As Object, count As Long
    Dim length As Double, along As Double, ax As Double, ay As Double, az As Double
    Dim rx As Double, ry As Double, rz As Double, size As Double
890     callInputs = "cylindrical face point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
892     bodies = PartDocument(doc).GetBodies2(0, False)
893     If Not IsEmpty(bodies) Then
894         For Each body In bodies
    stepLabel = currentIdentity & ": GetFaces"
896             entities = body.GetFaces()
897             If Not IsEmpty(entities) Then
898                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
900                     closeFlag = entity.GetClosestPointOn(x, y, z)
901                     If (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2 <= 0.0000001 ^ 2 Then
    stepLabel = currentIdentity & ": GetSurface"
903                         Set surface = entity.GetSurface()
904                         If Not surface Is Nothing Then
    stepLabel = currentIdentity & ": IsCylinder"
906                             If surface.IsCylinder() Then
    stepLabel = currentIdentity & ": CylinderParams"
908                                 params = surface.CylinderParams
909                                 length = Sqr(params(3) ^ 2 + params(4) ^ 2 + params(5) ^ 2)
910                                 If length > 0 Then
911                                     ax = params(3) / length: ay = params(4) / length: az = params(5) / length
912                                     along = (x - params(0)) * ax + (y - params(1)) * ay + (z - params(2)) * az
913                                     rx = x - params(0) - along * ax: ry = y - params(1) - along * ay: rz = z - params(2) - along * az
914                                     size = Sqr(rx ^ 2 + ry ^ 2 + rz ^ 2)
915                                     If size > 0.000000001 Then
916                                         If Abs((rx * nx + ry * ny + rz * nz) / size) >= 0.999999 Then
917                                             count = count + 1
918                                             Set CylinderFace = entity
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
929     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities (cylindrical faces only)"
End Function

Private Function ComponentCylinderGeom(ByVal componentName As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
934     Set assemblyDoc = doc
935     On Error GoTo Failed
936     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
938     Set doc = component.GetModelDoc2()
939     Require doc, "Component model is not loaded"
940     Set entity = CylinderFace(x, y, z, nx, ny, nz)
941     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
943     Set ComponentCylinderGeom = component.GetCorrespondingEntity(entity)
944     Require ComponentCylinderGeom, "Component entity mapping failed"
945     Exit Function
Failed:
947     message = "(line " & CStr(Erl) & "): " & Err.Description
948     Set doc = assemblyDoc
949     Err.Raise 5, , message
End Function

Private Function TangentSide(ByVal component As Object, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double, ByVal px As Double, ByVal py As Double, ByVal pz As Double, ByVal wantOutside As Boolean, ByVal radius As Double, ByRef sideOk As Boolean) As String
    ' Round 7: IComponent2.GetBox (assembly coordinates, metres) is padded by about 0.44 mm, so the side is
    ' judged by the box CENTRE along the plane normal: +radius is outside, -radius is inside (SIDE_TOL).
    Dim box As Variant, index As Long, sign As Double, plane As Double
    Dim a As Double, b As Double, low As Double, high As Double, centre As Double
    stepLabel = currentIdentity & ": GetBox"
958     box = component.GetBox(False, False)
959     If Not IsArray(box) Then Err.Raise 5, , "Component box unavailable after the tangent mate"
960     If nx <> 0 Then
961         index = 0: sign = nx: plane = px
    ElseIf ny <> 0 Then
963         index = 1: sign = ny: plane = py
    Else
965         index = 2: sign = nz: plane = pz
    End If
967     a = sign * (box(index) - plane)
968     b = sign * (box(index + 3) - plane)
969     low = a: high = b
970     If b < a Then
971         low = b: high = a
    End If
973     centre = (low + high) / 2
974     If wantOutside Then
975         sideOk = Abs(centre - radius) <= SIDE_TOL
    Else
977         sideOk = Abs(centre + radius) <= SIDE_TOL
    End If
979     TangentSide = "component box along the plane normal is " & Replace(Format$(low * 1000, "0.0000"), ",", ".") & ".." & Replace(Format$(high * 1000, "0.0000"), ",", ".") & " mm from the plane, centre " & Replace(Format$(centre * 1000, "0.0000"), ",", ".") & " mm, cylinder radius " & Replace(Format$(radius * 1000, "0.0000"), ",", ".") & " mm (wanted " & IIf(wantOutside, "outside: centre at +radius", "inside: centre at -radius") & ")"
End Function

Private Function CylinderRadius(ByVal entity As Object) As Double
    ' IFace2.GetSurface -> ISurface.CylinderParams: origin xyz, axis xyz, radius (metres).
    Dim surface As Object, params As Variant
    stepLabel = currentIdentity & ": GetSurface"
986     Set surface = entity.GetSurface()
987     Require surface, "The cylindrical face has no surface"
    stepLabel = currentIdentity & ": CylinderParams"
989     params = surface.CylinderParams
990     If Not IsArray(params) Then Err.Raise 5, , "The cylindrical face surface has no CylinderParams"
991     CylinderRadius = CDbl(params(6))
End Function

Private Function ArrayHas(ByVal values As Variant, ByVal wanted As String) As Boolean
    Dim item As Variant
996     For Each item In values
997         If CStr(item) = wanted Then ArrayHas = True
    Next item
End Function

Private Function ComponentInstances() As Object
    Dim map As Object, key As Variant, component As Object
1003     Set map = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": Keys"
1005     For Each key In components.Keys
1006         Set component = components(key)
    stepLabel = currentIdentity & ": Name2"
1008         map(CStr(key)) = CStr(component.Name2)
    Next key
1010     Set ComponentInstances = map
End Function

Private Sub ActivateConfiguration(ByVal model As Object, ByVal configName As String, ByVal what As String)
    ' ShowConfiguration2 with the active configuration checked first. Round 8 (field, 34.4.0, A08a/A08b): it returned
    ' False for the configuration that was already active (the new one right after AddConfiguration, and the one a
    ' reopened file starts in), though switching to another configuration returned True each time. So an
    ' already-active configuration is not asked for again, and a False return counts only when the active
    ' configuration is not the wanted one afterwards.
    Dim shown As Boolean, nowActive As String
    stepLabel = currentIdentity & ": Name"
1021     If model.ConfigurationManager.ActiveConfiguration.Name = configName Then
1022         RecordMitigation "showconfiguration-already-active", False, True
1023         Exit Sub
    End If
    stepLabel = currentIdentity & ": ShowConfiguration2"
1026     shown = model.ShowConfiguration2(configName)
    stepLabel = currentIdentity & ": Name"
1028     nowActive = model.ConfigurationManager.ActiveConfiguration.Name
1029     If nowActive = configName Then
1030         If Not shown Then
1031             RecordMitigation "showconfiguration-false-but-active", True, True
1032             fallbackSuccesses("showconfiguration-false-but-active") = fallbackSuccesses("showconfiguration-false-but-active") + 1
        End If
1034         Exit Sub
    End If
1036     Err.Raise 5, , "Cannot activate " & what & " " & configName & ": ShowConfiguration2 returned " & CStr(shown) & " and the active configuration is " & nowActive
End Sub

Private Sub AddConfigurationState(ByVal configName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A second configuration with some components suppressed in it.
    Dim configManager As Object, config As Object, existing As Variant, item As Variant, names As String
    Dim master As String, wanted As String, entry As Object, component As Object
    Dim instance As String, statuses As String, attempt As Long, status As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1045     Set configManager = doc.ConfigurationManager
1046     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": GetConfigurationNames"
1048     existing = doc.GetConfigurationNames()
1049     If Not IsEmpty(existing) Then
1050         For Each item In existing
1051             If Len(names) > 0 Then names = names & ", "
1052             names = names & CStr(item)
1053             If CStr(item) = configName Then Err.Raise 5, , "Configuration " & configName & " already exists (existing: " & names & ")"
        Next item
    End If
    stepLabel = currentIdentity & ": ActiveConfiguration"
1057     Set config = configManager.ActiveConfiguration
1058     Require config, "No active configuration"
    stepLabel = currentIdentity & ": Name"
1060     master = config.Name
    ' Options 0: no alternate name, BOM, suppress-by-default or hide-by-default flags.
    stepLabel = currentIdentity & ": AddConfiguration"
1063     Set config = configManager.AddConfiguration(configName, "", "", 0, "", "")
1064     Require config, "AddConfiguration returned no configuration: name=" & configName & " existing=" & names
    stepLabel = currentIdentity & ": ActiveConfiguration"
1066     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1068     If config.Name <> configName Then
1069         RecordMitigation "configuration-activate-after-add", True, True
1070         ActivateConfiguration doc, configName, "the new configuration"
1071         fallbackSuccesses("configuration-activate-after-add") = fallbackSuccesses("configuration-activate-after-add") + 1
    End If
1073     For Each item In targets
        ' Round 7: fetch the component again in the now-active configuration (the object from before the
        ' switch can be stale); if SetSuppression2 still fails, rebuild once and try again.
1076         instance = CStr(components(CStr(item)).Name2)
1077         statuses = ""
1078         For attempt = 0 To 1
1079             If attempt = 1 Then
1080                 RecordMitigation "configuration-suppress-rebuild", True, True
    stepLabel = currentIdentity & ": EditRebuild3"
1082                 statuses = statuses & "EditRebuild3 returned " & CStr(doc.EditRebuild3()) & "; "
            End If
    stepLabel = currentIdentity & ": ClearSelection2"
1085             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": GetComponentByName"
1087             Set component = AssemblyDocument(doc).GetComponentByName(instance)
1088             Require component, "GetComponentByName(" & instance & ") returned nothing in configuration " & configName
1089             Set components(CStr(item)) = component
    stepLabel = currentIdentity & ": SetSuppression2"
1091             status = component.SetSuppression2(0)
1092             statuses = statuses & "SetSuppression2(0) on " & instance & " in configuration " & configName & " returned " & CStr(status) & "; "
1093             If status = swSuppressionChangeOk Then
1094                 If attempt = 1 Then fallbackSuccesses("configuration-suppress-rebuild") = fallbackSuccesses("configuration-suppress-rebuild") + 1
1095                 AppendLog currentFolder, currentIdentity, "option", 0, 0, "configuration suppression: " & statuses
1096                 Exit For
            End If
        Next attempt
1099         If status <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: " & statuses & "(swSuppressionError_e: 0 bad component, 1 bad state, 2 ok, 3 change failed)"
    Next item
1101     wanted = master
1102     If requestedActive <> "master" Then wanted = configName
1103     ActivateConfiguration doc, wanted, "configuration (configurations: " & names & ", " & configName & ")"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1105     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1107     If config.Name <> wanted Then Err.Raise 5, , "Active configuration is " & config.Name & ", expected " & wanted
1108     Set entry = CreateObject("Scripting.Dictionary")
1109     entry("kind") = "configuration"
1110     entry("master") = master
1111     entry("name") = configName
1112     entry("active") = wanted
1113     entry("targets") = targets
1114     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1116     stateChecks.Add entry
End Sub

Private Sub AddDisplayStateState(ByVal stateName As String, ByVal targets As Variant, ByVal requestedActive As String)
    ' A display state (IConfiguration.CreateDisplayState) with some components hidden in it.
    Dim configManager As Object, config As Object, states As Variant, item As Variant, names As String
    Dim defaultState As String, wanted As String, entry As Object, component As Object, count As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1124     Set configManager = doc.ConfigurationManager
1125     Require configManager, "Configuration manager unavailable"
    stepLabel = currentIdentity & ": ActiveConfiguration"
1127     Set config = configManager.ActiveConfiguration
1128     Require config, "No active configuration"
    stepLabel = currentIdentity & ": GetDisplayStates"
1130     states = config.GetDisplayStates()
1131     If Not IsEmpty(states) Then
1132         For Each item In states
1133             If Len(names) > 0 Then names = names & ", "
1134             names = names & CStr(item)
1135             defaultState = CStr(item)
1136             count = count + 1
        Next item
    End If
1139     If count <> 1 Then Err.Raise 5, , "Expected the one default display state in the new assembly, found " & CStr(count) & ": " & names
1140     If defaultState = stateName Then Err.Raise 5, , "Display state " & stateName & " already exists (existing: " & names & ")"
    stepLabel = currentIdentity & ": CreateDisplayState" & " " & apiInputs & " " & callInputs
1142     If Not config.CreateDisplayState(stateName) Then Err.Raise 5, , "CreateDisplayState(" & stateName & ") failed (existing: " & names & ")"
    stepLabel = currentIdentity & ": ApplyDisplayState"
1144     If Not config.ApplyDisplayState(stateName) Then Err.Raise 5, , "ApplyDisplayState(" & stateName & ") failed"
1145     For Each item In targets
1146         Set component = components(CStr(item))
    stepLabel = currentIdentity & ": Visible"
1148         component.Visible = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1150         If component.Visible <> swComponentHidden Then
            ' The property put was ignored: name the display state explicitly.
1152             RecordMitigation "displaystate-setvisibility", True, True
    stepLabel = currentIdentity & ": SetVisibility"
1154             component.SetVisibility swComponentHidden, swSpecifyDisplayState, Array(stateName)
    stepLabel = currentIdentity & ": Visible"
1156             If component.Visible <> swComponentHidden Then Err.Raise 5, , "Component " & CStr(item) & " is still visible in display state " & stateName & " after Visible = 0 and SetVisibility(0, 3, [name])"
1157             fallbackSuccesses("displaystate-setvisibility") = fallbackSuccesses("displaystate-setvisibility") + 1
        End If
    Next item
1160     wanted = defaultState
1161     If requestedActive <> "Default" Then wanted = stateName
    stepLabel = currentIdentity & ": ApplyDisplayState"
1163     If Not config.ApplyDisplayState(wanted) Then Err.Raise 5, , "ApplyDisplayState(" & wanted & ") failed"
1164     Set entry = CreateObject("Scripting.Dictionary")
1165     entry("kind") = "display_state"
1166     entry("default") = defaultState
1167     entry("name") = stateName
1168     entry("active") = wanted
1169     entry("targets") = targets
1170     Set entry("components") = ComponentInstances()
    stepLabel = currentIdentity & ": Add"
1172     stateChecks.Add entry
End Sub

Private Function SavedComponents(ByVal model As Object) As Object
    Dim parts As Object, everyComponent As Variant, item As Variant, component As Object
1177     Set parts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetComponents"
1179     everyComponent = AssemblyDocument(model).GetComponents(True)
1180     If Not IsEmpty(everyComponent) Then
1181         For Each item In everyComponent
1182             Set component = item
    stepLabel = currentIdentity & ": Name2"
1184             Set parts(CStr(component.Name2)) = component
        Next item
    End If
1187     Set SavedComponents = parts
End Function

Private Function ReadBackConfiguration(ByVal model As Object, ByVal entry As Object) As String
    Dim existing As Variant, item As Variant, label As Variant, names As String, count As Long, found As Long
    Dim configManager As Object, config As Object, active As String, parts As Object, component As Object
    Dim instanceMap As Object, expected As Boolean
    stepLabel = currentIdentity & ": GetConfigurationNames"
1195     existing = model.GetConfigurationNames()
1196     For Each item In existing
1197         If Len(names) > 0 Then names = names & ", "
1198         names = names & CStr(item)
1199         count = count + 1
1200         If CStr(item) = CStr(entry("master")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1202     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has configurations " & names & ", expected " & CStr(entry("master")) & " and " & CStr(entry("name"))
    stepLabel = currentIdentity & ": ConfigurationManager"
1204     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1206     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": Name"
1208     active = config.Name
1209     If active <> CStr(entry("active")) Then Err.Raise 5, , "Saved file has configuration " & active & " active, expected " & CStr(entry("active"))
1210     Set instanceMap = entry("components")
1211     For Each item In existing
1212         ActivateConfiguration model, CStr(item), "saved configuration"
1213         Set parts = SavedComponents(model)
    stepLabel = currentIdentity & ": Keys"
1215         For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1217             If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found in configuration " & CStr(item)
1218             Set component = parts(CStr(instanceMap(label)))
1219             expected = (CStr(item) = CStr(entry("name"))) And ArrayHas(entry("targets"), CStr(label))
    stepLabel = currentIdentity & ": IsSuppressed"
1221             If CBool(component.IsSuppressed()) <> expected Then Err.Raise 5, , "Saved configuration " & CStr(item) & ": component " & CStr(label) & " suppressed=" & CStr(Not expected) & ", expected " & CStr(expected)
        Next label
    Next item
1224     ActivateConfiguration model, active, "saved configuration (reactivating)"
1225     ReadBackConfiguration = "configurations=" & names & " active=" & active & " suppressed-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/")
End Function

Private Sub CheckVisibility(ByVal model As Object, ByVal entry As Object, ByVal state As String)
    Dim parts As Object, label As Variant, component As Object, instanceMap As Object, expected As Long
1230     Set parts = SavedComponents(model)
1231     Set instanceMap = entry("components")
    stepLabel = currentIdentity & ": Keys"
1233     For Each label In instanceMap.Keys
    stepLabel = currentIdentity & ": Exists"
1235         If Not parts.Exists(CStr(instanceMap(label))) Then Err.Raise 5, , "Saved component " & CStr(label) & " (" & CStr(instanceMap(label)) & ") not found"
1236         Set component = parts(CStr(instanceMap(label)))
1237         expected = swComponentVisible
1238         If state = CStr(entry("name")) And ArrayHas(entry("targets"), CStr(label)) Then expected = swComponentHidden
    stepLabel = currentIdentity & ": Visible"
1240         If component.Visible <> expected Then Err.Raise 5, , "Saved display state " & state & ": component " & CStr(label) & " visible=" & CStr(component.Visible) & ", expected " & CStr(expected)
    Next label
End Sub

Private Function ReadBackDisplayState(ByVal model As Object, ByVal entry As Object) As String
    Dim configManager As Object, config As Object, states As Variant, item As Variant
    Dim names As String, count As Long, found As Long
    stepLabel = currentIdentity & ": ConfigurationManager"
1248     Set configManager = model.ConfigurationManager
    stepLabel = currentIdentity & ": ActiveConfiguration"
1250     Set config = configManager.ActiveConfiguration
    stepLabel = currentIdentity & ": GetDisplayStates"
1252     states = config.GetDisplayStates()
1253     For Each item In states
1254         If Len(names) > 0 Then names = names & ", "
1255         names = names & CStr(item)
1256         count = count + 1
1257         If CStr(item) = CStr(entry("default")) Or CStr(item) = CStr(entry("name")) Then found = found + 1
    Next item
1259     If count <> 2 Or found <> 2 Then Err.Raise 5, , "Saved file has display states " & names & ", expected " & CStr(entry("default")) & " and " & CStr(entry("name"))
    ' As opened, the active display state is the one that was saved.
1261     CheckVisibility model, entry, CStr(entry("active"))
1262     For Each item In states
    stepLabel = currentIdentity & ": ApplyDisplayState"
1264         If Not config.ApplyDisplayState(CStr(item)) Then Err.Raise 5, , "Cannot apply saved display state " & CStr(item)
1265         CheckVisibility model, entry, CStr(item)
    Next item
1267     ReadBackDisplayState = "display states=" & names & " hidden-in-" & CStr(entry("name")) & "=" & Join(entry("targets"), "/") & " saved-active=" & CStr(entry("active"))
End Function

Private Function CheckSavedStates(ByVal path As String) As String
    ' Reopen the saved assembly and read its configurations / display states back.
    Dim model As Object, errors As Long, warnings As Long, entry As Variant, report As String, message As String
    stepLabel = currentIdentity & ": OpenDoc6"
1274     Set model = app.OpenDoc6(path, swDocASSEMBLY, swOpenDocOptions_Silent, "", errors, warnings)
1275     If errors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(errors) & " reopening the saved assembly to read its states back"
1276     Require model, "The saved assembly could not be reopened to read its states back"
1277     On Error GoTo Failed
1278     For Each entry In stateChecks
1279         If Len(report) > 0 Then report = report & "; "
1280         If CStr(entry("kind")) = "configuration" Then
1281             report = report & ReadBackConfiguration(model, entry)
        Else
1283             report = report & ReadBackDisplayState(model, entry)
        End If
    Next entry
    stepLabel = currentIdentity & ": CloseDoc"
1287     app.CloseDoc model.GetTitle()
1288     CheckSavedStates = "saved file read back: " & report
1289     Exit Function
Failed:
1291     message = "(line " & CStr(Erl) & "): " & Err.Description
    stepLabel = currentIdentity & ": CloseDoc"
1293     app.CloseDoc model.GetTitle()
1294     Err.Raise 5, , message
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
1299     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
1301     Set feature = doc.FirstFeature()
1302     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1304         If feature.GetTypeName2() = "RefPlane" Then
1305             If count = wanted Then Exit Do
1306             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1309         Set feature = feature.GetNextFeature()
    Loop
1311     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
1313     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1315     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
1316     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
1318         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
1319         Require feature, "Reference plane failed"
1320         Set feature = NewestFeature()
    End If
1322     Require feature, "Reference plane failed"
1323     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1329     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1331     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1333     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
1334     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
1336     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
1338     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1340     doc.ClearSelection2 True
1341     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
1343     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
1344     Set WorldAxis = NewestFeature()
1345     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
1351     Set vertex = edge.GetStartVertex()
1352     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
1354     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
1356     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
1357     For i = 0 To 1
1358         Set vertex = vertices(i)
1359         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
1361         point = vertex.GetPoint()
1362         If PointDistance(point, startPoint) <= 0.0000001 Then
1363             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
1365             radii(i) = endRadius
        Else
1367             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
1370     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
1371     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
1375     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
1381     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
1382     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
1384     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
1389     ReDim result(LBound(values) To UBound(values))
1390     For i = LBound(values) To UBound(values)
1391         result(i) = CDbl(values(i))
    Next i
1393     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
1398     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
1400     Set point = app.GetMathUtility().CreatePoint(coordinates)
1401     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1403     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
1405     Set point = point.MultiplyTransform(sketchTransform)
1406     Require point, "Math point transform failed"
1407     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
1410         values = point.ArrayData
1411         RecordMitigation "arraydata-copy-always"
1412         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
1413             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
1415             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
1419         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
1430     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
1431     matrix = TransformValues(sketchTransform)
1432     If Not MatrixUsable(matrix) Then Exit Function
1433     localValues = MatrixPoint(matrix, x, y, z)
1434     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
1435     RecordMitigation "localpoint-arraydata-mismatch"
1436     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
1439     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
1448     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
1449     If planar Then
1450         mapped = PlaneMap(x, y, z)
1451         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
1452             RecoverLocalPoint = mapped
1453             Exit Function
        End If
    End If
1456     RecordMitigation "localpoint-zero-detected"
1457     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
1458     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
1459     If Not matrixLogged Then
1460         If IsArray(matrix) Then
1461             note = note & " matrix=" & NumberList(matrix)
        Else
1463             note = note & " matrix=unavailable"
        End If
1465         matrixLogged = True
    End If
1467     If MatrixUsable(matrix) Then
1468         localValues = MatrixPoint(matrix, x, y, z)
1469         If planar Then
1470             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
1471                 RecordMitigation "localpoint-matrix-mismatch"
1472                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
1473                 localValues = Empty
            End If
        End If
1476         If IsArray(localValues) Then
1477             RecordMitigation "localpoint-matrix"
1478             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
1479             RecoverLocalPoint = localValues
1480             Exit Function
        End If
    End If
1483     If planar Then
1484         RecordMitigation "localpoint-planemap"
1485         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
1486         RecoverLocalPoint = mapped
1487         Exit Function
    End If
1489     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
1490     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
1496     On Error GoTo Failed
1497     TransformValues = sketchTransform.ArrayData
1498     Exit Function
Failed:
1500     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1506     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1516     If Not IsArray(matrix) Then Exit Function
1517     first = LBound(matrix)
1518     If UBound(matrix) - first < 12 Then Exit Function
1519     For i = 0 To 12
1520         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1522     For i = 0 To 2
1523         For j = 0 To 2
1524             dot = 0#
1525             For k = 0 To 2
1526                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1528             expected = 0#
1529             If i = j Then expected = 1#
1530             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1533     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1539     first = LBound(matrix)
1540     scaleFactor = CDbl(matrix(first + 12))
1541     For j = 0 To 2
1542         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1544     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1549     For i = LBound(values) To UBound(values)
1550         If i > LBound(values) Then text = text & ","
1551         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1553     NumberList = text
End Function

Private Sub BeginEntity()
1557     If swMajor < 34 Then Exit Sub
1558     oldAddToDB = doc.SketchManager.AddToDB
1559     entityModeSaved = True
1560     doc.SketchManager.AddToDB = True
1561     RecordMitigation "addtodb-always"
1562     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1566     If Not entityModeSaved Then Exit Sub
1567     doc.SketchManager.AddToDB = oldAddToDB
1568     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1574     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1576     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1578     Set display = doc.AddDimension2(x, y, z)
1579     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1581     Set value = display.GetDimension2(0)
1582     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1584     value.SystemValue = size
1585     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
1592     Set equations = doc.GetEquationMgr()
1593     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
1595     index = equations.Add2(equations.GetCount(), text, True)
1596     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
1602     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
1604     text = """" & target.FullName & """ = " & rightSide
1605     AddEquation text
1606     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
1607     Set drivenDimensions(drivenCount) = target
1608     drivenExpected(drivenCount) = expected
1609     drivenLabels(drivenCount) = label & ": " & text
1610     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
1615     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
1617         measured = drivenDimensions(i).SystemValue
1618         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1626     Set feature = doc.FeatureByPositionReverse(0)
1627     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1629         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1631     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1637     Set feature = doc.FirstFeature()
1638     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1640         If feature.GetTypeName2() = wanted Then
1641             Set FindFeature = feature
1642             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1645         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1651     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1652     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1658     bodies = SolidBodies()
1659     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1661         properties = body.GetMassProperties(1#)
1662         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1664     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1671     direction(axisIndex) = side
1672     bodies = SolidBodies()
1673     first = True
1674     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1676         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1677         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1682         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1683         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1689     measured = MeasuredVolume()
1690     tolerance = 0.0001 * Abs(expected)
1691     If tolerance < 0.05 Then tolerance = 0.05
1692     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1693     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1698     measured = MeasuredExtreme(axisIndex, side)
1699     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1700     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1701     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1706     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1707     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1708     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1713     Set feature = FindFeature("SheetMetal")
1714     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1716     Set sheetData = feature.GetDefinition()
1717     Require sheetData, "Sheet-Metal feature data unavailable"
1718     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1723             Set allowance = sheetData.GetCustomBendAllowance()
1724             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1726             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1728             measured = allowance.KFactor
    End Select
1730     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1731     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1735     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1736     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
1742     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1744         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1745         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1747         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1749         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
1752     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1754     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
1755     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean, ByVal reverseMember As String) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
1765     baseRoute = ""
1766     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
1767     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1768     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1770     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
1771     If Not feature Is Nothing Then
1772         baseRoute = "insert"
1773         Set BaseFlangeFeature = feature
1774         Exit Function
    End If
1776     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
1780     RecordMitigation "baseflange-doc-example", True, True
1781     PrepareBaseFlange profileFeature, kFactor, False
1782     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1784     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
1785     If Not feature Is Nothing Then
1786         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
1788         Set sheet = FindFeature("SheetMetal")
1789         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
1791         Set sheetData = sheet.GetDefinition()
1792         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1794         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
1796         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1798         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
1800         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1802         sheetData.ReleaseSelectionAccess
1803         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
1804         baseRoute = "insert"
1805         Set BaseFlangeFeature = feature
1806         Exit Function
    End If
1808     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
1810     RecordMitigation "baseflange-featuredata", True, True
1811     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1812     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1814     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
1815     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
1817     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
1819     baseData.Thickness = thickness
    ' Round 7 (field, 34.4.0): ReverseThickness set before CreateFeature had no effect on the built side. The
    ' member named by the caller (ReverseThickness first, then ReverseDirection) is set after Initialize and Thickness.
1822     If reverseMember = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseThickness"
1824         baseData.ReverseThickness = False
    stepLabel = currentIdentity & ": ReverseDirection"
1826         baseData.ReverseDirection = reverseSide
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
1829         baseData.ReverseThickness = reverseSide
    End If
    stepLabel = currentIdentity & ": BendRadius"
1832     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
1834     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": ReverseThickness"
1836     callInputs = callInputs & " " & reverseMember & "=" & CStr(reverseSide) & " (read back: ReverseThickness=" & CStr(baseData.ReverseThickness) & " ReverseDirection=" & CStr(baseData.ReverseDirection) & ")"
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1838     Set feature = doc.FeatureManager.CreateFeature(baseData)
1839     If Not feature Is Nothing Then
1840         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
1841         baseRoute = "featuredata"
1842         Set BaseFlangeFeature = feature
1843         Exit Function
    End If
1845     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
1846     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Sub FlipBuiltBaseFlange(ByVal member As String, ByRef tried As String)
    ' IFeature.GetDefinition -> IBaseFlangeFeatureData.AccessSelections, toggle the member, IFeature.ModifyDefinition.
    Dim flange As Object, baseFlangeData As Object, before As Boolean, modified As Boolean
1852     Set flange = FindFeature("SMBaseFlange")
1853     Require flange, "No base-flange feature to modify"
    stepLabel = currentIdentity & ": GetDefinition"
1855     Set baseFlangeData = flange.GetDefinition()
1856     Require baseFlangeData, "Base flange feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1858     If Not baseFlangeData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "IBaseFlangeFeatureData.AccessSelections failed"
1859     If member = "ReverseDirection" Then
    stepLabel = currentIdentity & ": ReverseDirection"
1861         before = baseFlangeData.ReverseDirection
    stepLabel = currentIdentity & ": ReverseDirection"
1863         baseFlangeData.ReverseDirection = Not before
    Else
    stepLabel = currentIdentity & ": ReverseThickness"
1866         before = baseFlangeData.ReverseThickness
    stepLabel = currentIdentity & ": ReverseThickness"
1868         baseFlangeData.ReverseThickness = Not before
    End If
    stepLabel = currentIdentity & ": ModifyDefinition"
1871     modified = flange.ModifyDefinition(baseFlangeData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1873     baseFlangeData.ReleaseSelectionAccess
1874     tried = tried & member & " " & CStr(before) & " -> " & CStr(Not before) & ", ModifyDefinition returned " & CStr(modified) & "; "
1875     If Not modified Then Err.Raise 5, , "ModifyDefinition could not toggle " & member & " on the base flange (" & tried & ")"
End Sub

Private Function BaseFlangeSide(ByVal axisIndex As Long, ByVal side As Long, ByVal origin As Double, ByVal depth As Double, ByRef near As Double, ByRef far As Double) As String
    ' "ok", "wrong" (the thickness is on the other side of the sketch) or "other", with the measured extent in mm.
1880     near = MeasuredExtreme(axisIndex, -side)
1881     far = MeasuredExtreme(axisIndex, side)
1882     If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then
1883         BaseFlangeSide = "ok"
    ElseIf Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001 Then
1885         BaseFlangeSide = "wrong"
    Else
1887         BaseFlangeSide = "other"
    End If
End Function

Private Sub BaseFlangeRefuse(ByVal near As Double, ByVal far As Double, ByVal origin As Double)
1892     Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
End Sub

Private Sub BaseFlangeUndo()
    stepLabel = currentIdentity & ": EditUndo2"
1897     doc.EditUndo2 1
1898     If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the requested side of the sketch plane;
    ' a wrong side is undone and rebuilt: ThickenDir reversed, then (feature-data route) ReverseDirection, then
    ' the built feature is flipped with ModifyDefinition. Never accepts the wrong side.
    Dim profileFeature As Object, feature As Object, tried As String, member As Variant
    Dim near As Double, far As Double, origin As Double, depth As Double, verdict As String
1907     Set profileFeature = lastFeature
1908     Require profileFeature, "Base flange profileFeature sketch missing"
1909     origin = planeOffset * 1000#
1910     depth = thickness * 1000#
    ' Step 0: the recipe's side.
1912     Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
1913     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1914     If verdict = "other" Then BaseFlangeRefuse near, far, origin
1915     If verdict = "wrong" Then
        ' Step 1: undo and rebuild with the reverse flag.
1917         RecordMitigation "baseflange-thicken-reverse", True, True
1918         BaseFlangeUndo
1919         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseThickness")
1920         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1921         If verdict = "ok" Then
1922             fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
        ElseIf verdict = "other" Or baseRoute <> "featuredata" Then
1924             BaseFlangeRefuse near, far, origin
        Else
            ' Step 2: the other reverse member, IBaseFlangeFeatureData.ReverseDirection.
1927             RecordMitigation "baseflange-reverse-direction", True, True
1928             BaseFlangeUndo
1929             Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, True, "ReverseDirection")
1930             verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1931             If verdict = "ok" Then
1932                 fallbackSuccesses("baseflange-reverse-direction") = fallbackSuccesses("baseflange-reverse-direction") + 1
            ElseIf verdict = "other" Then
1934                 BaseFlangeRefuse near, far, origin
            Else
                ' Step 3: build it as the recipe says, then flip the BUILT feature with ModifyDefinition.
1937                 RecordMitigation "baseflange-modify-reverse", True, True
1938                 BaseFlangeUndo
1939                 Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, False, "ReverseThickness")
1940                 verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1941                 For Each member In Array("ReverseThickness", "ReverseDirection")
1942                     If verdict = "ok" Then Exit For
1943                     If verdict = "other" Then BaseFlangeRefuse near, far, origin
1944                     FlipBuiltBaseFlange CStr(member), tried
1945                     verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
1946                     tried = tried & CStr(member) & " -> extent " & NumberList(Array(near, far)) & " mm; "
1947                     If verdict = "wrong" And CStr(member) = "ReverseThickness" Then
1948                         FlipBuiltBaseFlange CStr(member), tried
1949                         verdict = BaseFlangeSide(axisIndex, side, origin, depth, near, far)
                    End If
                Next member
1952                 If verdict <> "ok" Then Err.Raise 5, , "Base flange thickness stays on the wrong side of its sketch after the reverse flag before CreateFeature, ReverseDirection and a ModifyDefinition toggle of each (" & callInputs & "; " & tried & ")"
1953                 fallbackSuccesses("baseflange-modify-reverse") = fallbackSuccesses("baseflange-modify-reverse") + 1
            End If
        End If
    End If
1957     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
1958     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
1967     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
1969     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
1970     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
1972     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1974     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
1976     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1978     Set profileSketch = doc.SketchManager.ActiveSketch
1979     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1981     matrix = TransformValues(profileSketch.ModelToSketchTransform)
1982     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
1983     If IsArray(spanStart) Then
1984         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
1985         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
1986         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
1990         doc.ClearSelection2 True
1991         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
1993         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
1995         segments = profileSketch.GetSketchSegments()
1996         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
1997         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
1999         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
2001         Set endPoint = profileLine.GetEndPoint2()
2002         Require startPoint, "Converted flange edge has no start point"
2003         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
2005         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
2007         pb = Array(endPoint.X, endPoint.Y, 0#)
2008         count = 4
    End If
2010     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
2011     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
2012     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
2013     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
2014     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
2015     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
2016     For i = 0 To count - 2
2017         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
2018         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2020         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
2021         EndEntity
2022         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
2025     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2027     doc.SketchManager.InsertSketch True
2028     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
2032     Set flangeEdges(0) = edge
2033     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
2034     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
2042     ReDim edges(count - 1)
2043     ReDim sketches(count - 1)
2044     For i = 0 To count - 1
2045         Set edges(i) = flangeEdges(i)
2046         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2049     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
2050     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
2051     edgeList = edges
2052     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
2054     result = flangeData.AddEdges(edgeList, sketchList)
2055     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
2057     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
2059     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
2061     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
2063     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
2065     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
2067     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
2069     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
2071     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
2073     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
2075     flangeData.UseDefaultBendRelief = (reliefMode = 0)
2076     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
2078         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
2080         flangeData.UseReliefRatio = (reliefMode = 1)
2081         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
2083             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
2086             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
2088             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
2092     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
2093     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2095     Set feature = doc.FeatureManager.CreateFeature(flangeData)
2096     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
2098     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
2099     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
2100         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
2102     Set FlangeFeature = feature
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Variant, cornerItem As Object, reliefError As Long, index As Long
    Dim bodyList As Variant, scopeBefore As Object, scopeError As Long
2112     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
2114     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2116     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
2117     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
2119     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
2121     reliefError = cornerData.CollectAllCorners(reliefType, corners)
2122     If reliefError = swCornerReliefError_InvalidBody Then
        ' Round 8 (field, 34.4.0, S03a-f/S05a): swCornerReliefError_e 2 is InvalidBody. The feature data has no body to
        ' look for corners in until SetBodyScope names the sheet-metal body; scope it to the part's one solid body and
        ' collect again, then once more after Initialize again if it is still InvalidBody.
2126         RecordMitigation "corner-relief-body-scope", True, True
2127         bodyList = SolidBodies()
2128         callInputs = callInputs & "; CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody); solid bodies in the part: " & CStr(UBound(bodyList) - LBound(bodyList) + 1)
2129         If UBound(bodyList) <> LBound(bodyList) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e 2 (InvalidBody) and the part has " & CStr(UBound(bodyList) - LBound(bodyList) + 1) & " solid bodies, so there is no one body to pass to SetBodyScope: " & callInputs
    stepLabel = currentIdentity & ": GetBodyScope"
2131         Set scopeBefore = cornerData.GetBodyScope()
    stepLabel = currentIdentity & ": SetBodyScope"
2133         scopeError = cornerData.SetBodyScope(bodyList(LBound(bodyList)))
2134         callInputs = callInputs & "; GetBodyScope before=" & IIf(scopeBefore Is Nothing, "Nothing", "a body") & "; SetBodyScope(the solid body) returned " & CStr(scopeError)
2135         If scopeError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.SetBodyScope returned swCornerReliefError_e " & CStr(scopeError) & ": " & callInputs
2136         corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2138         reliefError = cornerData.CollectAllCorners(reliefType, corners)
2139         If reliefError = swCornerReliefError_InvalidBody Then
2140             callInputs = callInputs & "; CollectAllCorners after SetBodyScope returned 2 again, Initialize(TwoBend) once more"
    stepLabel = currentIdentity & ": Initialize"
2142             If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False after SetBodyScope: " & callInputs
2143             corners = Empty
    stepLabel = currentIdentity & ": CollectAllCorners"
2145             reliefError = cornerData.CollectAllCorners(reliefType, corners)
        End If
2147         If reliefError = 0 Then fallbackSuccesses("corner-relief-body-scope") = fallbackSuccesses("corner-relief-body-scope") + 1
    End If
2149     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2150     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
2151     For index = LBound(corners) To UBound(corners)
2152         Set cornerItem = corners(index)
2153         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
2155             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
2157             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
2159             cornerItem.SlotWidth = sizeValue
        End If
    Next index
2162     For index = 0 To UBound(corners) - LBound(corners)
    stepLabel = currentIdentity & ": GetCornerAtIndex"
2164         reliefError = cornerData.GetCornerAtIndex(index, holder)
2165         If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
2166         Set cornerItem = holder
2167         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": SlotLength"
2169             If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
        End If
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2173     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
2174     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
2175     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
2185     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2187     b = edge.GetEndVertex().GetPoint()
2188     length = PointDistance(a, b)
2189     If kind = "width" Then
2190         If PointDistance(corner, b) < 0.000000001 Then
2191             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
2193             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
2195         startAt = firstValue: endAt = firstValue + secondValue
    Else
2197         k = 0
2198         For i = 1 To 2
2199             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
2201         If b(k) < a(k) Then
2202             swap = a: a = b: b = swap
        End If
2204         startAt = firstValue: endAt = length - secondValue
    End If
2206     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
2207     For i = 0 To 2
2208         unit(i) = (b(i) - a(i)) / length
2209         startPoint(i) = a(i) + unit(i) * startAt
2210         endPoint(i) = a(i) + unit(i) * endAt
    Next i
2212     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
2219     first = LBound(matrix)
2220     du = pb(0) - pa(0): dv = pb(1) - pa(1)
2221     length = Sqr(du * du + dv * dv)
2222     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
2223     nu = -dv / length: nv = du / length
2224     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
2225     If component * side < 0 Then
2226         nu = -nu: nv = -nv: component = -component
    End If
2228     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
2229     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long) As Object
    ' Point and lengths in metres. A hem folded away from the requested side is
    ' deleted once and rebuilt with Reverse; the side is measured, not assumed.
    Dim feature As Object, attempt As Long, reverseSide As Boolean, before As Double, grew As Boolean, after As Double, measuredText As String
2236     before = MeasuredExtreme(hemAxis, 1)
2237     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2239         doc.ClearSelection2 True
2240         Pick Geom("edge", x, y, z, dx, dy, dz), False, 0
2241         callInputs = "Type=" & CStr(hemType) & " Position=Inside(" & CStr(swHemPositionTypeInside) & ") Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap))
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
2243         Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
2244         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
2245         after = MeasuredExtreme(hemAxis, 1)
2246         If Len(measuredText) > 0 Then measuredText = measuredText & ", "
2247         measuredText = measuredText & "Reverse=" & CStr(reverseSide) & ": " & Replace(Format$(after, "0.0000"), ",", ".") & " mm"
2248         grew = after > before + 0.001
2249         If grew = (hemSide > 0) Then Exit For
2250         If attempt = 1 Then Err.Raise 5, , "Hem folded away from the requested side with both Reverse values (" & callInputs & "); the " & Mid$("XYZ", hemAxis + 1, 1) & "+ extreme of the body was " & Replace(Format$(before, "0.0000"), ",", ".") & " mm before the hem and, after it, " & measuredText & " (a hem toward the requested side must " & IIf(hemSide > 0, "raise", "leave") & " it by more than 0.001 mm)"
2251         RecordMitigation "hem-reverse-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2253         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2255         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side hem selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2257         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the hem folded the wrong way"
2258         reverseSide = True
    Next attempt
2260     If reverseSide Then fallbackSuccesses("hem-reverse-retry") = fallbackSuccesses("hem-reverse-retry") + 1
    stepLabel = currentIdentity & ": GetTypeName2"
2262     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
2263     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
2268     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
2269     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
2270         RecordMitigation "hem-edge-at-flange-top", False, True
2271         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2276     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ArrayData"
2286     matrix = view.ModelToViewTransform.ArrayData
2287     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2288     first = LBound(matrix)
2289     For i = 0 To 5
2290         ones = 0
2291         zeros = 0
2292         For j = 0 To 2
2293             If i < 3 Then
2294                 value = CDbl(matrix(first + 3 * i + j))
            Else
2296                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2298             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2299             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2301         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2303     For i = 0 To 2
2304         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2311     first = LBound(matrix)
2312     For j = 0 To 2
2313         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2315     For i = 0 To 2
2316         For j = 0 To 2
2317             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2320     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2324     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2332     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2337     For i = 0 To 2
2338         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2340     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2346     stored = record(key)
2347     If convert = 0 Then
2348         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2350         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": GetName2"
2361     viewName = view.GetName2()
    stepLabel = currentIdentity & ": ArrayData"
2363     matrix = view.ModelToViewTransform.ArrayData
2364     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": GetVisibleEntities2"
2366     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2367     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2368     Set found = New Collection
2369     For Each entity In raw
    stepLabel = currentIdentity & ": GetCurve"
2371         Set curve = entity.GetCurve()
2372         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": IsLine"
2374             If curve.IsLine() Then
2375                 Set record = CreateObject("Scripting.Dictionary")
2376                 record("kind") = "line"
2377                 Set record("entity") = entity
    stepLabel = currentIdentity & ": GetPoint"
2379                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
2381                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": Add"
2383                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": CircleParams"
2386                 parameters = curve.CircleParams
2387                 Set record = CreateObject("Scripting.Dictionary")
2388                 record("kind") = "circle"
2389                 Set record("entity") = entity
2390                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": Add"
2392                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": Count"
2397     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2398     chosen = -1
2399     For convert = 0 To 1
2400         ok = True
2401         For Each record In found
2402             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2403             If record("kind") = "line" Then
2404                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2407         If ok Then
2408             chosen = convert
2409             Exit For
        End If
    Next convert
2412     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2413     spaceName = IIf(chosen = 0, "model", "view")
2414     For Each record In found
2415         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2416         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
2418     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2424     For Each record In records
2425         If record("kind") = "line" Then
2426             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2427                 Set PlanSingle = record
2428                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2437     For Each record In records
2438         If record("kind") = "circle" Then
2439             If NearFlat(record("a"), point) Then
2440                 Set PlanReference = record
2441                 Exit Function
            End If
        End If
    Next record
2445     For Each record In records
2446         If record("kind") = "line" Then
2447             a = record("a")
2448             b = record("b")
2449             runX = b(0) - a(0)
2450             runY = b(1) - a(1)
2451             size = Sqr(runX * runX + runY * runY)
2452             If size > 0.000000001 Then
2453                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2454                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2455                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2456                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2457                         Set PlanReference = record
2458                         Exit Function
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
2470     dx = second(0) - first(0)
2471     dy = second(1) - first(1)
2472     length = Sqr(dx * dx + dy * dy)
2473     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2474     Set lineRecord = PlanSingle(records, first, second)
2475     If Not lineRecord Is Nothing Then
2476         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2478         DimensionPlan.Add lineRecord
2479         Exit Function
    End If
2481     Set one = PlanReference(records, first, dx / length, dy / length)
2482     Set two = PlanReference(records, second, dx / length, dy / length)
2483     If one Is Nothing Or two Is Nothing Then Exit Function
2484     If one Is two Then Exit Function
2485     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": Add"
2487     DimensionPlan.Add one
    stepLabel = currentIdentity & ": Add"
2489     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2493     On Error GoTo Failed
2494     Pick entity, appendSelection, 0
2495     TryPick = True
2496     Exit Function
Failed:
2498     TryPick = False
End Function

Private Function DrawingView(ByVal path As String, ByVal orientation As String, ByVal label As String, ByVal x As Double, ByVal y As Double, ByVal source As Object) As Object
    ' The base view (a model view by name) or a projected view of `source`, at scale 1:1.
    Dim created As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2505     doc.ClearSelection2 True
2506     If source Is Nothing Then
2507         callInputs = "view=" & orientation & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
2509         Set created = drawingInterface.CreateDrawViewFromModelView3(path, orientation, x, y, 0#)
    Else
    stepLabel = currentIdentity & ": GetName2"
2512         callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y))
    stepLabel = currentIdentity & ": SelectByID2" & " " & apiInputs & " " & callInputs
2514         If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
2516         Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
    End If
2518     Require created, "The " & label & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2520     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ScaleDecimal"
2522     If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then
2523         RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": UseSheetScale"
2525         created.UseSheetScale = 0
    stepLabel = currentIdentity & ": ScaleDecimal"
2527         created.ScaleDecimal = 1#
    stepLabel = currentIdentity & ": ScaleDecimal"
2529         If Abs(created.ScaleDecimal - 1#) > 0.000000001 Then Err.Raise 5, , "The " & label & " view scale is " & NumberList(Array(created.ScaleDecimal)) & ", not 1:1, after setting it: " & callInputs
2530         fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
    End If
2532     Set DrawingView = created
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2538     For Each record In plan
2539         If Len(kinds) > 0 Then kinds = kinds & "+"
2540         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": GetName2"
2543     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": ActivateView"
2545     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2547     doc.ClearSelection2 True
2548     Set pickView = view
2549     i = 0
2550     For Each record In plan
2551         If Not TryPick(record("entity"), i > 0) Then
2552             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": SelectEntity" & " " & apiInputs & " " & callInputs
2554             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2555             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2557         i = i + 1
    Next record
2559     Set pickView = Nothing
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2561     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": Count"
2563     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDimension2"
2565     Set display = doc.AddDimension2(textX, textY, 0#)
2566     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": GetDimension2"
2568     Set dimensionValue = display.GetDimension2(0)
2569     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": SystemValue"
2571     measured = dimensionValue.SystemValue / 0.001
2572     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
2574     doc.ClearSelection2 True
2575     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2581     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": GetFirstView"
2583     Set view = drawingInterface.GetFirstView()
2584     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": GetFirstDisplayDimension5"
2586         Set display = view.GetFirstDisplayDimension5()
2587         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": GetDimension2"
2589             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2590             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": GetName2"
2592             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": Exists"
2594             If seen.Exists(key) Then
2595                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": Add"
2598                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": GetNext3"
2601             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": GetNextView"
2604         Set view = view.GetNextView()
    Loop
2606     For i = LBound(expected) To UBound(expected)
2607         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": Exists"
2609         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2610         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": Remove"
2612             seen.Remove key
        Else
2614             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": Count"
2618     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2619     DrawingReadBack = listing
End Function

Private Sub BuildDrawing(ByVal modelId As String, ByVal low As Variant, ByVal high As Variant, ByVal dims As Variant, ByVal layout As Variant)
    ' D05a: sheet 1:1, base view, two projected views, each linear dimension on the view edges its model
    ' points project to, then a read-back of every dimension in the drawing. layout: the three view
    ' positions (x, y pairs) and the dimension text step, metres.
    Dim sheetObject As Object, views(2) As Object, labels As Variant, axes(2) As Long, k As Long, index As Long
    Dim cacheRecords(2) As Collection, cacheDrop(2) As Long, cacheSpace(2) As String, cacheDone(2) As Boolean
    Dim dimensionItem As Variant, plan As Collection, chosenView As Long, activeView As Object, outline As Variant
    Dim expected() As Double, measured As Double, text As String, viewText As String
2630     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": GetCurrentSheet"
2632     Set sheetObject = drawingInterface.GetCurrentSheet()
2633     Require sheetObject, "The new drawing has no current sheet"
2634     callInputs = "Numerator=1 Denominator=1"
    stepLabel = currentIdentity & ": SetScale"
2636     If Not sheetObject.SetScale(1#, 1#, False, False) Then Err.Raise 5, , "ISheet.SetScale(1, 1) failed: " & callInputs
2637     labels = Array("base", "vertical", "beside")
2638     Set views(0) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "*Top", "base", layout(0), layout(1), Nothing)
2639     Set views(1) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "vertical", layout(2), layout(3), views(0))
2640     Set views(2) = DrawingView(currentFolder & "\" & modelId & ".sldprt", "", "beside", layout(4), layout(5), views(0))
2641     For k = 0 To 2
2642         Set activeView = views(k)
2643         axes(k) = ViewDrop(activeView)
2644         If Len(viewText) > 0 Then viewText = viewText & ", "
    stepLabel = currentIdentity & ": GetName2"
2646         viewText = viewText & labels(k) & " " & activeView.GetName2() & " looks along " & Mid$("XYZ", axes(k) + 1, 1)
    Next k
2648     If axes(0) <> 1 Or axes(1) <> 2 Then Err.Raise 5, , "The views look along the wrong axes (" & viewText & "; the L is seen along Y and the hole along Z)"
2649     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet scale 1:1, views " & viewText
2650     ReDim expected(UBound(dims))
2651     For index = 0 To UBound(dims)
2652         dimensionItem = dims(index)
2653         expected(index) = CDbl(dimensionItem(0))
2654         chosenView = -1
2655         For k = 0 To 2
2656             If Not cacheDone(k) Then
2657                 Set activeView = views(k)
2658                 Set cacheRecords(k) = DrawingEdges(activeView, low, high, cacheDrop(k), cacheSpace(k))
2659                 cacheDone(k) = True
            End If
2661             Set plan = DimensionPlan(cacheRecords(k), FlatPoint(dimensionItem(1), cacheDrop(k)), FlatPoint(dimensionItem(2), cacheDrop(k)))
2662             If Not plan Is Nothing Then
2663                 chosenView = k
2664                 Exit For
            End If
        Next k
2667         If chosenView < 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(dimensionItem(0))) & " dimension between " & NumberList(dimensionItem(1)) & " and " & NumberList(dimensionItem(2)) & " (m)"
2668         Set activeView = views(chosenView)
    stepLabel = currentIdentity & ": GetOutline"
2670         outline = activeView.GetOutline()
2671         measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + layout(6) * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + layout(6) * (index + 1), CDbl(dimensionItem(0)), "dimension " & CStr(index + 1))
2672         text = ""
    stepLabel = currentIdentity & ": Count"
2674         For k = 0 To plan.Count - 1
2675             If k > 0 Then text = text & " + "
2676             text = text & plan(k + 1)("kind")
        Next k
    stepLabel = currentIdentity & ": GetName2"
2679         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(dimensionItem(0))) & ": " & labels(chosenView) & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & cacheSpace(chosenView) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
    Next index
2681     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & DrawingReadBack(expected)
End Sub

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2688     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2690     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2691     On Error Resume Next
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
2693     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2694     If Err.Number = 0 Then SaveFile path
2695     failureNumber = Err.Number
2696     failure = Err.Description
2697     failingStep = stepLabel
2698     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
2700     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2701     stepLabel = failingStep
2702     On Error GoTo 0
2703     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2704     stepLabel = currentIdentity & ": DXF file check"
2705     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
2707     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": GetFile"
2709     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": GetFileName"
2711     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
2716     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
2717     Set BreakCornerFeature = NewestFeature()
2718     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2720     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
2726     Set FoldedFlatPattern = FindFeature("FlatPattern")
2727     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
2729     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
2730     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
2731     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
2743     along = distance: across = distance * Tan(angle)
2744     If wantFlipped Then
2745         wanted = across: other = along
    Else
2747         wanted = along: other = across
    End If
2749     flipBit = wantFlipped
2750     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
2752         doc.ClearSelection2 True
2753         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
2754         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2756         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
2757         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
2758         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
2760         closeFlag = face.GetClosestPointOn(ex, ey, ez)
2761         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
2762         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
2763         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
2764         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
2766         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2768         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
2770         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
2771         flipBit = Not flipBit
    Next attempt
2773     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
2774     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
2781     RecordMitigation "fillet3-variable-doc-example", True, True
2782     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
2784     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
2786         doc.ClearSelection2 True
2787         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
2790     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
2791     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String, firstCount As Long, accessed As Boolean, failureNumber As Long
2802     RecordMitigation "fillet-variable-featuredata", True, True
2803     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
2804     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
2805     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
2807     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
2809     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
2810     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
2812     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
2813     Set edgeArray(0) = edge
2814     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
2816     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
2818     count = filletData.FilletItemsCount
2819     If count <> 2 Then
        ' Round 7 (field, 34.4.0): FilletItemsCount was -1 right after Edges. AccessSelections first, edge set again.
2821         RecordMitigation "fillet-variable-access-selections", True, True
2822         firstCount = count
2823         callInputs = callInputs & "; FilletItemsCount=" & CStr(count) & " right after Edges"
2824         On Error Resume Next
    stepLabel = currentIdentity & ": AccessSelections"
2826         accessed = filletData.AccessSelections(doc, Nothing)
2827         failureNumber = Err.Number
2828         failure = Err.Description
2829         Err.Clear
2830         On Error GoTo 0
2831         If failureNumber <> 0 Then
            ' Round 8 (field, 34.4.0, P04d/e): "Automation error: the object invoked has disconnected from its clients".
            ' The feature data object is gone after it, no member can read the fillet items of new data without it,
            ' and the other two routes returned no feature: nothing is left to try, so the recipe fails here, with that reason.
2835             variableFilletDead = "ISimpleFilletFeatureData2.AccessSelections failed with """ & Replace(Replace(failure, vbCr, " "), vbLf, " ") & """ after FilletItemsCount was " & CStr(firstCount) & " right after Edges, FeatureFillet3 returned no feature in both shapes, and the feature data has no other way to reach its fillet items (" & callInputs & ")"
2836             Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision: " & variableFilletDead
        End If
2838         callInputs = callInputs & "; AccessSelections returned " & CStr(accessed)
    stepLabel = currentIdentity & ": Edges"
2840         filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
2842         count = filletData.FilletItemsCount
2843         If count <> 2 Then
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2845             If accessed Then filletData.ReleaseSelectionAccess
2846             Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge (" & CStr(firstCount) & " before AccessSelections); two end-vertex items expected (" & callInputs & ")"
        End If
2848         fallbackSuccesses("fillet-variable-access-selections") = fallbackSuccesses("fillet-variable-access-selections") + 1
    End If
    stepLabel = currentIdentity & ": GetStartVertex"
2851     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
2853     Set ends(1) = edge.GetEndVertex()
2854     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
2856         Set filletItem = filletData.GetFilletItemAtIndex(index)
2857         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
2858         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
2860         point = filletItem.GetPoint()
2861         failure = Err.Description
2862         If Err.Number <> 0 Then point = Empty
2863         Err.Clear
2864         On Error GoTo 0
2865         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
2866         matched = -1
2867         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
2869             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
2871         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
2872         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
2873         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
2875         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
2878     If accessed Then filletData.ReleaseSelectionAccess
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
2880     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
2881     If VariableFilletFeatureData Is Nothing Then
2882         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
2884         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function DesignId(ByVal index As Long) As String
2889     Select Case index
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
3001     Select Case index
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
        Case 97: Unsupported = "The operation vocabulary has no helix, spiral or plane-normal-to-curve operation; SolidCraft cannot take f, g and h directly either."
        Case 98: Unsupported = "The operation vocabulary has no helix, spiral or plane-normal-to-curve operation; SolidCraft cannot take f, g and h directly either."
        Case 99: Unsupported = "The operation vocabulary has no helix, spiral or plane-normal-to-curve operation; SolidCraft cannot take f, g and h directly either."
        Case 100: Unsupported = "The operation vocabulary has no helix, spiral or plane-normal-to-curve operation; SolidCraft cannot take f, g and h directly either."
        Case 101: Unsupported = "The operation vocabulary has no helix, spiral or plane-normal-to-curve operation; SolidCraft cannot take f, g and h directly either."
        Case 102: Unsupported = "The operation vocabulary has no helix, spiral or plane-normal-to-curve operation; SolidCraft cannot take f, g and h directly either."
        Case 103: Unsupported = "The operation vocabulary has no helix, spiral or plane-normal-to-curve operation; SolidCraft cannot take f, g and h directly either."
        Case 104: Unsupported = "The operation vocabulary has no helix, spiral or plane-normal-to-curve operation; SolidCraft cannot take f, g and h directly either."
        Case 105: Unsupported = ""
        Case 106: Unsupported = ""
    End Select
End Function

Private Function VersionGate(ByVal index As Long, ByVal major As Long) As String
3113     Select Case index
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
3125     Select Case index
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
3237     checkFailures = ""
3238     checkReport = ""
3239     Select Case index
        Case 0
3241             ExpectVolume 6000.0#
3242             ExpectBound 0, -1, -10.0#
3243             ExpectBound 1, -1, -15.0#
3244             ExpectBound 2, -1, 0.0#
3245             ExpectBound 0, 1, 10.0#
3246             ExpectBound 1, 1, 15.0#
3247             ExpectBound 2, 1, 10.0#
        Case 1
3249             ExpectVolume 7200.0#
3250             ExpectBound 0, -1, -10.0#
3251             ExpectBound 1, -1, -15.0#
3252             ExpectBound 2, -1, 0.0#
3253             ExpectBound 0, 1, 10.0#
3254             ExpectBound 1, 1, 15.0#
3255             ExpectBound 2, 1, 12.0#
        Case 2
3257             ExpectVolume 62831.85#
3258             ExpectBound 0, -1, -30.0#
3259             ExpectBound 1, -1, -30.0#
3260             ExpectBound 2, -1, 0.0#
3261             ExpectBound 0, 1, 30.0#
3262             ExpectBound 1, 1, 30.0#
3263             ExpectBound 2, 1, 40.0#
        Case 3
3265             ExpectVolume 47123.89#
3266             ExpectBound 2, -1, 0.0#
3267             ExpectBound 2, 1, 40.0#
        Case 4
3269             ExpectVolume 5803.65#
3270             ExpectBound 0, -1, -10.0#
3271             ExpectBound 1, -1, -15.0#
3272             ExpectBound 2, -1, 0.0#
3273             ExpectBound 0, 1, 10.0#
3274             ExpectBound 1, 1, 15.0#
3275             ExpectBound 2, 1, 10.0#
        Case 5
3277             ExpectVolume 5671.7#
3278             ExpectBound 0, -1, -10.0#
3279             ExpectBound 1, -1, -15.0#
3280             ExpectBound 2, -1, 0.0#
3281             ExpectBound 0, 1, 10.0#
3282             ExpectBound 1, 1, 15.0#
3283             ExpectBound 2, 1, 10.0#
        Case 6
3285             ExpectVolume 5991.42#
3286             ExpectBound 0, -1, -10.0#
3287             ExpectBound 1, -1, -15.0#
3288             ExpectBound 2, -1, 0.0#
3289             ExpectBound 0, 1, 10.0#
3290             ExpectBound 1, 1, 15.0#
3291             ExpectBound 2, 1, 10.0#
        Case 7
3293             ExpectVolume 5980.69#
3294             ExpectBound 0, -1, -10.0#
3295             ExpectBound 1, -1, -15.0#
3296             ExpectBound 2, -1, 0.0#
3297             ExpectBound 0, 1, 10.0#
3298             ExpectBound 1, 1, 15.0#
3299             ExpectBound 2, 1, 10.0#
        Case 8
3301             ExpectVolume 5982.83#
3302             ExpectBound 0, -1, -10.0#
3303             ExpectBound 1, -1, -15.0#
3304             ExpectBound 2, -1, 0.0#
3305             ExpectBound 0, 1, 10.0#
3306             ExpectBound 1, 1, 15.0#
3307             ExpectBound 2, 1, 10.0#
        Case 9
3309             ExpectBound 0, -1, -10.0#
3310             ExpectBound 1, -1, -15.0#
3311             ExpectBound 2, -1, 0.0#
3312             ExpectBound 0, 1, 10.0#
3313             ExpectBound 1, 1, 15.0#
3314             ExpectBound 2, 1, 10.0#
        Case 10
3316             ExpectBound 0, -1, -10.0#
3317             ExpectBound 1, -1, -15.0#
3318             ExpectBound 2, -1, 0.0#
3319             ExpectBound 0, 1, 10.0#
3320             ExpectBound 1, 1, 15.0#
3321             ExpectBound 2, 1, 10.0#
        Case 11
3323             ExpectVolume 5990.0#
3324             ExpectBound 0, -1, -10.0#
3325             ExpectBound 1, -1, -15.0#
3326             ExpectBound 2, -1, 0.0#
3327             ExpectBound 0, 1, 10.0#
3328             ExpectBound 1, 1, 15.0#
3329             ExpectBound 2, 1, 10.0#
        Case 12
3331             ExpectVolume 5977.5#
3332             ExpectBound 0, -1, -10.0#
3333             ExpectBound 1, -1, -15.0#
3334             ExpectBound 2, -1, 0.0#
3335             ExpectBound 0, 1, 10.0#
3336             ExpectBound 1, 1, 15.0#
3337             ExpectBound 2, 1, 10.0#
        Case 13
3339             ExpectVolume 5980.0#
3340             ExpectBound 0, -1, -10.0#
3341             ExpectBound 1, -1, -15.0#
3342             ExpectBound 2, -1, 0.0#
3343             ExpectBound 0, 1, 10.0#
3344             ExpectBound 1, 1, 15.0#
3345             ExpectBound 2, 1, 10.0#
        Case 14
3347             ExpectVolume 5980.0#
3348             ExpectBound 0, -1, -10.0#
3349             ExpectBound 1, -1, -15.0#
3350             ExpectBound 2, -1, 0.0#
3351             ExpectBound 0, 1, 10.0#
3352             ExpectBound 1, 1, 15.0#
3353             ExpectBound 2, 1, 10.0#
        Case 15
3355             ExpectVolume 5976.91#
3356             ExpectBound 0, -1, -10.0#
3357             ExpectBound 1, -1, -15.0#
3358             ExpectBound 2, -1, 0.0#
3359             ExpectBound 0, 1, 10.0#
3360             ExpectBound 1, 1, 15.0#
3361             ExpectBound 2, 1, 10.0#
        Case 16
3363             ExpectVolume 5976.91#
3364             ExpectBound 0, -1, -10.0#
3365             ExpectBound 1, -1, -15.0#
3366             ExpectBound 2, -1, 0.0#
3367             ExpectBound 0, 1, 10.0#
3368             ExpectBound 1, 1, 15.0#
3369             ExpectBound 2, 1, 10.0#
        Case 17
3371             ExpectVolume 2098.5#
3372             ExpectBound 0, -1, -10.0#
3373             ExpectBound 1, -1, -15.0#
3374             ExpectBound 2, -1, 0.0#
3375             ExpectBound 0, 1, 10.0#
3376             ExpectBound 1, 1, 15.0#
3377             ExpectBound 2, 1, 10.0#
        Case 18
3379             ExpectVolume 2672.0#
3380             ExpectBound 0, -1, -10.0#
3381             ExpectBound 1, -1, -15.0#
3382             ExpectBound 2, -1, 0.0#
3383             ExpectBound 0, 1, 10.0#
3384             ExpectBound 1, 1, 15.0#
3385             ExpectBound 2, 1, 10.0#
        Case 19
3387             ExpectVolume 11623.01#
3388             ExpectBound 0, -1, 0.0#
3389             ExpectBound 1, -1, 0.0#
3390             ExpectBound 2, -1, 0.0#
3391             ExpectBound 0, 1, 60.0#
3392             ExpectBound 1, 1, 40.0#
3393             ExpectBound 2, 1, 5.0#
        Case 20
3395             ExpectVolume 11497.35#
3396             ExpectBound 0, -1, 0.0#
3397             ExpectBound 1, -1, 0.0#
3398             ExpectBound 2, -1, 0.0#
3399             ExpectBound 0, 1, 60.0#
3400             ExpectBound 1, 1, 40.0#
3401             ExpectBound 2, 1, 5.0#
        Case 21
3403             ExpectVolume 13288.94#
3404             ExpectBound 0, -1, -30.0#
3405             ExpectBound 1, -1, -30.0#
3406             ExpectBound 2, -1, 0.0#
3407             ExpectBound 0, 1, 30.0#
3408             ExpectBound 1, 1, 30.0#
3409             ExpectBound 2, 1, 5.0#
        Case 22
3411             ExpectVolume 13006.19#
3412             ExpectBound 0, -1, -30.0#
3413             ExpectBound 1, -1, -30.0#
3414             ExpectBound 2, -1, 0.0#
3415             ExpectBound 0, 1, 30.0#
3416             ExpectBound 1, 1, 30.0#
3417             ExpectBound 2, 1, 5.0#
        Case 23
3419             ExpectVolume 6250.0#
3420             ExpectBound 0, -1, -10.0#
3421             ExpectBound 1, -1, -20.0#
3422             ExpectBound 2, -1, 0.0#
3423             ExpectBound 0, 1, 10.0#
3424             ExpectBound 1, 1, 20.0#
3425             ExpectBound 2, 1, 10.0#
        Case 24
3427             ExpectVolume 6300.0#
3428             ExpectBound 0, -1, -10.0#
3429             ExpectBound 1, -1, -20.0#
3430             ExpectBound 2, -1, 0.0#
3431             ExpectBound 0, 1, 10.0#
3432             ExpectBound 1, 1, 20.0#
3433             ExpectBound 2, 1, 10.0#
        Case 25
3435             ExpectVolume 825.71#
        Case 26
3437             ExpectVolume 1290.17#
        Case 27
3439             ExpectBound 0, -1, -10.0#
3440             ExpectBound 1, -1, -10.0#
3441             ExpectBound 2, -1, 0.0#
3442             ExpectBound 0, 1, 10.0#
3443             ExpectBound 1, 1, 10.0#
3444             ExpectBound 2, 1, 30.0#
        Case 28
3446             ExpectBound 0, -1, -10.0#
3447             ExpectBound 1, -1, -10.0#
3448             ExpectBound 2, -1, 0.0#
3449             ExpectBound 0, 1, 10.0#
3450             ExpectBound 1, 1, 10.0#
3451             ExpectBound 2, 1, 40.0#
        Case 29
3453             ExpectVolume 6000.0#
3454             ExpectSize 0, 20.0#
3455             ExpectSize 1, 30.0#
3456             ExpectSize 2, 10.0#
        Case 30
3458             ExpectVolume 9375.0#
3459             ExpectSize 0, 25.0#
3460             ExpectSize 1, 30.0#
3461             ExpectSize 2, 12.5#
        Case 31
3463             ExpectVolume 392.7#
3464             ExpectBound 0, -1, -5.0#
3465             ExpectBound 1, -1, -5.0#
3466             ExpectBound 2, -1, 15.0#
3467             ExpectBound 0, 1, 5.0#
3468             ExpectBound 1, 1, 5.0#
3469             ExpectBound 2, 1, 20.0#
        Case 32
3471             ExpectVolume 392.7#
3472             ExpectBound 0, -1, -5.0#
3473             ExpectBound 1, -1, -5.0#
3474             ExpectBound 2, -1, 20.0#
3475             ExpectBound 0, 1, 5.0#
3476             ExpectBound 1, 1, 5.0#
3477             ExpectBound 2, 1, 25.0#
        Case 33
3479             ExpectVolume 299.43#
        Case 34
3481             ExpectVolume 318.09#
        Case 35
3483             ExpectVolume 6000.0#
3484             ExpectBound 0, -1, -10.0#
3485             ExpectBound 1, -1, -15.0#
3486             ExpectBound 2, -1, 0.0#
3487             ExpectBound 0, 1, 10.0#
3488             ExpectBound 1, 1, 15.0#
3489             ExpectBound 2, 1, 10.0#
        Case 36
3491             ExpectVolume 6000.0#
3492             ExpectBound 0, -1, -10.0#
3493             ExpectBound 1, -1, -15.0#
3494             ExpectBound 2, -1, 0.0#
3495             ExpectBound 0, 1, 10.0#
3496             ExpectBound 1, 1, 15.0#
3497             ExpectBound 2, 1, 10.0#
        Case 37
3499             ExpectVolume 392.7#
3500             ExpectSize 0, 5.0#
3501             ExpectSize 1, 5.0#
3502             ExpectSize 2, 20.0#
        Case 38
3504             ExpectVolume 12000.0#
3505             ExpectBound 0, -1, 0.0#
3506             ExpectBound 1, -1, 0.0#
3507             ExpectBound 2, -1, 0.0#
3508             ExpectBound 0, 1, 100.0#
3509             ExpectBound 1, 1, 60.0#
3510             ExpectBound 2, 1, 2.0#
3511             ExpectSheet "bend_radius", 1.0#
3512             ExpectSheet "k_factor", 0.44#
3513             ExpectSheet "thickness", 2.0#
        Case 39
3515             ExpectVolume 15000.0#
3516             ExpectBound 0, -1, 0.0#
3517             ExpectBound 1, -1, 0.0#
3518             ExpectBound 2, -1, 0.0#
3519             ExpectBound 0, 1, 100.0#
3520             ExpectBound 1, 1, 60.0#
3521             ExpectBound 2, 1, 2.5#
3522             ExpectSheet "bend_radius", 1.0#
3523             ExpectSheet "k_factor", 0.44#
3524             ExpectSheet "thickness", 2.5#
        Case 40
3526             ExpectVolume 15428.32#
3527             ExpectBound 0, -1, 0.0#
3528             ExpectBound 1, -1, 0.0#
3529             ExpectBound 2, -1, 0.0#
3530             ExpectBound 0, 1, 100.0#
3531             ExpectBound 2, 1, 20.0#
3532             ExpectSheet "bend_radius", 1.0#
3533             ExpectSheet "k_factor", 0.44#
3534             ExpectSheet "thickness", 2.0#
        Case 41
3536             ExpectVolume 16428.32#
3537             ExpectBound 0, -1, 0.0#
3538             ExpectBound 1, -1, 0.0#
3539             ExpectBound 2, -1, 0.0#
3540             ExpectBound 0, 1, 100.0#
3541             ExpectBound 2, 1, 25.0#
3542             ExpectSheet "bend_radius", 1.0#
3543             ExpectSheet "k_factor", 0.44#
3544             ExpectSheet "thickness", 2.0#
        Case 42
3546             ExpectSheet "bend_radius", 1.0#
3547             ExpectSheet "k_factor", 0.44#
3548             ExpectSheet "thickness", 2.0#
        Case 43
3550             ExpectSheet "bend_radius", 1.0#
3551             ExpectSheet "k_factor", 0.44#
3552             ExpectSheet "thickness", 2.0#
        Case 44
3554             ExpectSheet "bend_radius", 1.0#
3555             ExpectSheet "k_factor", 0.44#
3556             ExpectSheet "thickness", 2.0#
        Case 45
3558             ExpectBound 0, -1, 0.0#
3559             ExpectBound 1, -1, 0.0#
3560             ExpectBound 2, -1, 0.0#
3561             ExpectBound 0, 1, 100.0#
3562             ExpectBound 2, 1, 20.0#
3563             ExpectSheet "bend_radius", 1.0#
3564             ExpectSheet "k_factor", 0.44#
3565             ExpectSheet "thickness", 2.0#
        Case 46
3567             ExpectBound 0, -1, 0.0#
3568             ExpectBound 1, -1, 0.0#
3569             ExpectBound 2, -1, 0.0#
3570             ExpectBound 0, 1, 100.0#
3571             ExpectBound 2, 1, 20.0#
3572             ExpectSheet "bend_radius", 1.0#
3573             ExpectSheet "k_factor", 0.44#
3574             ExpectSheet "thickness", 2.0#
        Case 47
3576             ExpectVolume 15428.32#
3577             ExpectBound 0, -1, 0.0#
3578             ExpectBound 1, -1, 0.0#
3579             ExpectBound 2, -1, 0.0#
3580             ExpectBound 0, 1, 100.0#
3581             ExpectBound 2, 1, 20.0#
3582             ExpectSheet "bend_radius", 1.0#
3583             ExpectSheet "k_factor", 0.44#
3584             ExpectSheet "thickness", 2.0#
        Case 49
3586             ExpectBound 0, -1, 0.0#
3587             ExpectBound 1, -1, 0.0#
3588             ExpectBound 2, -1, 0.0#
3589             ExpectBound 2, 1, 20.0#
3590             ExpectSheet "bend_radius", 1.0#
3591             ExpectSheet "k_factor", 0.44#
3592             ExpectSheet "thickness", 2.0#
        Case 50
3594             ExpectBound 0, -1, 0.0#
3595             ExpectBound 1, -1, 0.0#
3596             ExpectBound 2, -1, 0.0#
3597             ExpectBound 2, 1, 20.0#
3598             ExpectSheet "bend_radius", 1.0#
3599             ExpectSheet "k_factor", 0.44#
3600             ExpectSheet "thickness", 2.0#
        Case 51
3602             ExpectBound 0, -1, 0.0#
3603             ExpectBound 1, -1, 0.0#
3604             ExpectBound 2, -1, 0.0#
3605             ExpectBound 2, 1, 20.0#
3606             ExpectSheet "bend_radius", 1.0#
3607             ExpectSheet "k_factor", 0.44#
3608             ExpectSheet "thickness", 2.0#
        Case 52
3610             ExpectBound 0, -1, 0.0#
3611             ExpectBound 1, -1, 0.0#
3612             ExpectBound 2, -1, 0.0#
3613             ExpectBound 2, 1, 20.0#
3614             ExpectSheet "bend_radius", 1.0#
3615             ExpectSheet "k_factor", 0.44#
3616             ExpectSheet "thickness", 2.0#
        Case 53
3618             ExpectBound 0, -1, 0.0#
3619             ExpectBound 1, -1, 0.0#
3620             ExpectBound 2, -1, 0.0#
3621             ExpectBound 2, 1, 20.0#
3622             ExpectSheet "bend_radius", 1.0#
3623             ExpectSheet "k_factor", 0.44#
3624             ExpectSheet "thickness", 2.0#
        Case 54
3626             ExpectBound 0, -1, 0.0#
3627             ExpectBound 1, -1, 0.0#
3628             ExpectBound 2, -1, 0.0#
3629             ExpectBound 2, 1, 20.0#
3630             ExpectSheet "bend_radius", 1.0#
3631             ExpectSheet "k_factor", 0.44#
3632             ExpectSheet "thickness", 2.0#
        Case 55
3634             ExpectVolume 16970.8#
3635             ExpectSheet "bend_radius", 1.0#
3636             ExpectSheet "k_factor", 0.44#
3637             ExpectSheet "thickness", 2.0#
        Case 56
3639             ExpectVolume 17027.88#
3640             ExpectSheet "bend_radius", 1.0#
3641             ExpectSheet "k_factor", 0.44#
3642             ExpectSheet "thickness", 2.0#
        Case 60
3644             ExpectVolume 16970.8#
3645             ExpectSheet "bend_radius", 1.0#
3646             ExpectSheet "k_factor", 0.44#
3647             ExpectSheet "thickness", 2.0#
        Case 61
3649             ExpectSheet "bend_radius", 1.0#
3650             ExpectSheet "k_factor", 0.44#
3651             ExpectSheet "thickness", 2.0#
        Case 62
3653             ExpectBound 0, -1, 0.0#
3654             ExpectBound 1, -1, 0.0#
3655             ExpectBound 2, -1, 0.0#
3656             ExpectBound 2, 1, 20.0#
3657             ExpectSheet "bend_radius", 1.0#
3658             ExpectSheet "k_factor", 0.44#
3659             ExpectSheet "thickness", 2.0#
        Case 63
3661             ExpectVolume 15428.32#
3662             ExpectSheet "bend_radius", 1.0#
3663             ExpectSheet "k_factor", 0.44#
3664             ExpectSheet "thickness", 2.0#
        Case 64
3666             ExpectVolume 15428.32#
3667             ExpectSheet "bend_radius", 1.0#
3668             ExpectSheet "k_factor", 0.44#
3669             ExpectSheet "thickness", 2.0#
        Case 65
3671             ExpectVolume 15428.32#
3672             ExpectSheet "bend_radius", 1.0#
3673             ExpectSheet "k_factor", 0.44#
3674             ExpectSheet "thickness", 2.0#
        Case 66
3676             ExpectVolume 15428.32#
3677             ExpectSheet "bend_radius", 1.0#
3678             ExpectSheet "k_factor", 0.44#
3679             ExpectSheet "thickness", 2.0#
        Case 67
3681             ExpectVolume 11996.14#
3682             ExpectBound 0, -1, 0.0#
3683             ExpectBound 1, -1, 0.0#
3684             ExpectBound 2, -1, 0.0#
3685             ExpectBound 0, 1, 100.0#
3686             ExpectBound 1, 1, 60.0#
3687             ExpectBound 2, 1, 2.0#
3688             ExpectSheet "bend_radius", 1.0#
3689             ExpectSheet "k_factor", 0.44#
3690             ExpectSheet "thickness", 2.0#
        Case 68
3692             ExpectVolume 11989.27#
3693             ExpectBound 0, -1, 0.0#
3694             ExpectBound 1, -1, 0.0#
3695             ExpectBound 2, -1, 0.0#
3696             ExpectBound 0, 1, 100.0#
3697             ExpectBound 1, 1, 60.0#
3698             ExpectBound 2, 1, 2.0#
3699             ExpectSheet "bend_radius", 1.0#
3700             ExpectSheet "k_factor", 0.44#
3701             ExpectSheet "thickness", 2.0#
        Case 69
3703             ExpectVolume 11984.55#
3704             ExpectBound 0, -1, 0.0#
3705             ExpectBound 1, -1, 0.0#
3706             ExpectBound 2, -1, 0.0#
3707             ExpectBound 0, 1, 100.0#
3708             ExpectBound 1, 1, 60.0#
3709             ExpectBound 2, 1, 2.0#
3710             ExpectSheet "bend_radius", 1.0#
3711             ExpectSheet "k_factor", 0.44#
3712             ExpectSheet "thickness", 2.0#
        Case 70
3714             ExpectVolume 11943.45#
3715             ExpectBound 0, -1, 0.0#
3716             ExpectBound 1, -1, 0.0#
3717             ExpectBound 2, -1, 0.0#
3718             ExpectBound 0, 1, 100.0#
3719             ExpectBound 1, 1, 60.0#
3720             ExpectBound 2, 1, 2.0#
3721             ExpectSheet "bend_radius", 1.0#
3722             ExpectSheet "k_factor", 0.44#
3723             ExpectSheet "thickness", 2.0#
        Case 71
3725             ExpectVolume 11830.35#
3726             ExpectBound 0, -1, 0.0#
3727             ExpectBound 1, -1, 0.0#
3728             ExpectBound 2, -1, 0.0#
3729             ExpectBound 0, 1, 100.0#
3730             ExpectBound 1, 1, 60.0#
3731             ExpectBound 2, 1, 2.0#
3732             ExpectSheet "bend_radius", 1.0#
3733             ExpectSheet "k_factor", 0.44#
3734             ExpectSheet "thickness", 2.0#
        Case 72
3736             ExpectVolume 11660.71#
3737             ExpectBound 0, -1, 0.0#
3738             ExpectBound 1, -1, 0.0#
3739             ExpectBound 2, -1, 0.0#
3740             ExpectBound 0, 1, 100.0#
3741             ExpectBound 1, 1, 60.0#
3742             ExpectBound 2, 1, 2.0#
3743             ExpectSheet "bend_radius", 1.0#
3744             ExpectSheet "k_factor", 0.44#
3745             ExpectSheet "thickness", 2.0#
        Case 73
3747             ExpectVolume 11660.71#
3748             ExpectBound 0, -1, 0.0#
3749             ExpectBound 1, -1, 0.0#
3750             ExpectBound 2, -1, 0.0#
3751             ExpectBound 0, 1, 100.0#
3752             ExpectBound 1, 1, 60.0#
3753             ExpectBound 2, 1, 2.0#
3754             ExpectSheet "bend_radius", 1.0#
3755             ExpectSheet "k_factor", 0.44#
3756             ExpectSheet "thickness", 2.0#
        Case 105
3758             ExpectVolume 9608.63#
3759             ExpectBound 0, -1, 0.0#
3760             ExpectBound 1, -1, 0.0#
3761             ExpectBound 2, -1, 0.0#
3762             ExpectBound 0, 1, 40.0#
3763             ExpectBound 1, 1, 30.0#
3764             ExpectBound 2, 1, 30.0#
    End Select
3766     FinishChecks
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
3770     Select Case index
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
3882     IsDrawing = Len(DrawingModel(index)) > 0
End Function

Private Function DrawingModel(ByVal index As Long) As String
3886     Select Case index
        Case 106: DrawingModel = "D04a"
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
3892     Select Case index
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
3968             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3969             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
3971             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3972             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
3974             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3975             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
3977             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3978             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
3980             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3981             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
3983             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3984             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
3986             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3987             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
3989             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3990             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
3992             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3993             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
3995             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3996             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
3998             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
3999             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
4001             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4002             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
4004             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
4005             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
4007             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4008             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
4010             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4011             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
4013             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4014             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
4016             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4017             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
4019             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4020             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
4022             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4023             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
4025             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4026             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
4028             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4029             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
4031             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4032             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
4034             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
4035             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
4046             If Len(Dir$(folder & "\" & "D04a.sldprt")) = 0 Then MissingDependency = "drawing: the model D04a was not built successfully"
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4055     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4058     doc.ClearSelection2 True
4059     StartSketch "XY", Nothing, 0.0#
4060     p = LocalPoint(0.0#, 0.0#, 0.0#)
4061     q = p
4062     p(0) = p(0) - 0.01#
4063     p(1) = p(1) - 0.015#
4064     q(0) = q(0) + 0.01#
4065     q(1) = q(1) + 0.015#
4066     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4067     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4069     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4070     EndEntity
4071     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4072     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4073     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4075     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4077     doc.SketchManager.InsertSketch True
4078     Set feature = NewestFeature()
4079     Remember "0", feature
4080     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4083     doc.ClearSelection2 True
4084     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4086     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4088     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4089     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4097     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4100     doc.ClearSelection2 True
4101     StartSketch "XY", Nothing, 0.0#
4102     p = LocalPoint(0.0#, 0.0#, 0.0#)
4103     q = p
4104     p(0) = p(0) - 0.01#
4105     p(1) = p(1) - 0.015#
4106     q(0) = q(0) + 0.01#
4107     q(1) = q(1) + 0.015#
4108     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4109     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4111     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4112     EndEntity
4113     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4114     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4115     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4117     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4119     doc.SketchManager.InsertSketch True
4120     Set feature = NewestFeature()
4121     Remember "0", feature
4122     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4125     doc.ClearSelection2 True
4126     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4128     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4130     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4131     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4140     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4143     doc.ClearSelection2 True
4144     StartSketch "XZ", Nothing, 0.0#
4145     p = LocalPoint(0.02#, 0.0#, 0.0#)
4146     q = LocalPoint(0.03#, 0.0#, 0.04#)
4147     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4148     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4150     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4151     EndEntity
4152     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4153     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4154     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4156     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4158     doc.SketchManager.InsertSketch True
4159     Set feature = NewestFeature()
4160     Remember "0", feature
4161     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4162     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4164     doc.ClearSelection2 True
4165     Set feature = Ref("last")
4166     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4168     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4170     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4172     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4174     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4175     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
4184     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4187     doc.ClearSelection2 True
4188     StartSketch "XZ", Nothing, 0.0#
4189     p = LocalPoint(0.02#, 0.0#, 0.0#)
4190     q = LocalPoint(0.03#, 0.0#, 0.04#)
4191     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4192     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4194     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4195     EndEntity
4196     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4197     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4198     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4200     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4202     doc.SketchManager.InsertSketch True
4203     Set feature = NewestFeature()
4204     Remember "0", feature
4205     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
4206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4208     doc.ClearSelection2 True
4209     Set feature = Ref("last")
4210     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4212     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4214     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4216     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
4218     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
4219     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4228     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4231     doc.ClearSelection2 True
4232     StartSketch "XY", Nothing, 0.0#
4233     p = LocalPoint(0.0#, 0.0#, 0.0#)
4234     q = p
4235     p(0) = p(0) - 0.01#
4236     p(1) = p(1) - 0.015#
4237     q(0) = q(0) + 0.01#
4238     q(1) = q(1) + 0.015#
4239     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4240     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4242     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4243     EndEntity
4244     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4245     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4246     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4248     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4250     doc.SketchManager.InsertSketch True
4251     Set feature = NewestFeature()
4252     Remember "0", feature
4253     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4254     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4256     doc.ClearSelection2 True
4257     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4259     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4261     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4262     Remember "1", feature
4263     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4264     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4266     doc.ClearSelection2 True
4267     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4268     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4270     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4271     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4280     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4281     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4283     doc.ClearSelection2 True
4284     StartSketch "XY", Nothing, 0.0#
4285     p = LocalPoint(0.0#, 0.0#, 0.0#)
4286     q = p
4287     p(0) = p(0) - 0.01#
4288     p(1) = p(1) - 0.015#
4289     q(0) = q(0) + 0.01#
4290     q(1) = q(1) + 0.015#
4291     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4292     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4294     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4295     EndEntity
4296     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4297     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4298     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4300     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4302     doc.SketchManager.InsertSketch True
4303     Set feature = NewestFeature()
4304     Remember "0", feature
4305     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4306     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4308     doc.ClearSelection2 True
4309     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4311     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4313     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4314     Remember "1", feature
4315     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4318     doc.ClearSelection2 True
4319     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
4320     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4322     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
4323     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4331     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4332     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4334     doc.ClearSelection2 True
4335     StartSketch "XY", Nothing, 0.0#
4336     p = LocalPoint(0.0#, 0.0#, 0.0#)
4337     q = p
4338     p(0) = p(0) - 0.01#
4339     p(1) = p(1) - 0.015#
4340     q(0) = q(0) + 0.01#
4341     q(1) = q(1) + 0.015#
4342     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4343     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4345     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4346     EndEntity
4347     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4348     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4349     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4351     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4353     doc.SketchManager.InsertSketch True
4354     Set feature = NewestFeature()
4355     Remember "0", feature
4356     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4359     doc.ClearSelection2 True
4360     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4362     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4364     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4365     Remember "1", feature
4366     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4367     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4369     doc.ClearSelection2 True
4370     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4372     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4373     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4374     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4382     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4385     doc.ClearSelection2 True
4386     StartSketch "XY", Nothing, 0.0#
4387     p = LocalPoint(0.0#, 0.0#, 0.0#)
4388     q = p
4389     p(0) = p(0) - 0.01#
4390     p(1) = p(1) - 0.015#
4391     q(0) = q(0) + 0.01#
4392     q(1) = q(1) + 0.015#
4393     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4394     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4396     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4397     EndEntity
4398     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4399     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4400     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4402     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4404     doc.SketchManager.InsertSketch True
4405     Set feature = NewestFeature()
4406     Remember "0", feature
4407     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4410     doc.ClearSelection2 True
4411     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4413     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4415     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4416     Remember "1", feature
4417     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
4418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4420     doc.ClearSelection2 True
4421     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4423     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4424     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4425     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4433     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4436     doc.ClearSelection2 True
4437     StartSketch "XY", Nothing, 0.0#
4438     p = LocalPoint(0.0#, 0.0#, 0.0#)
4439     q = p
4440     p(0) = p(0) - 0.01#
4441     p(1) = p(1) - 0.015#
4442     q(0) = q(0) + 0.01#
4443     q(1) = q(1) + 0.015#
4444     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4445     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4447     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4448     EndEntity
4449     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4450     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4451     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4453     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4455     doc.SketchManager.InsertSketch True
4456     Set feature = NewestFeature()
4457     Remember "0", feature
4458     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4459     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4461     doc.ClearSelection2 True
4462     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4464     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4466     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4467     Remember "1", feature
4468     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
4469     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4471     doc.ClearSelection2 True
4472     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
4473     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4475     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
4476     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4477     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
4487     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4490     doc.ClearSelection2 True
4491     StartSketch "XY", Nothing, 0.0#
4492     p = LocalPoint(0.0#, 0.0#, 0.0#)
4493     q = p
4494     p(0) = p(0) - 0.01#
4495     p(1) = p(1) - 0.015#
4496     q(0) = q(0) + 0.01#
4497     q(1) = q(1) + 0.015#
4498     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4499     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4501     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4502     EndEntity
4503     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4504     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4505     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4507     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4509     doc.SketchManager.InsertSketch True
4510     Set feature = NewestFeature()
4511     Remember "0", feature
4512     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4515     doc.ClearSelection2 True
4516     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4518     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4520     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4521     Remember "1", feature
4522     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
4523     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4525     doc.ClearSelection2 True
4526     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
4527     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
4528     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
4529     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4531     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
4532     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
4533     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
4534     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
4535     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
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
4580     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
4581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4583     doc.ClearSelection2 True
4584     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
4585     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
4586     If Len(variableFilletDead) > 0 Then Err.Raise 5, , "Variable fillet cannot be built on this SolidWorks revision (the routes were tried for the first variable fillet of this run and are not repeated): " & variableFilletDead
4587     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
4589     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
4590     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
4591     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
4592     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
4593     Remember "2", feature
End Sub

Private Sub Build11()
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
4636     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
4637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4639     doc.ClearSelection2 True
4640     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4642     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
4643     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4644     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4652     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4653     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4655     doc.ClearSelection2 True
4656     StartSketch "XY", Nothing, 0.0#
4657     p = LocalPoint(0.0#, 0.0#, 0.0#)
4658     q = p
4659     p(0) = p(0) - 0.01#
4660     p(1) = p(1) - 0.015#
4661     q(0) = q(0) + 0.01#
4662     q(1) = q(1) + 0.015#
4663     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4664     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4666     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4667     EndEntity
4668     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4669     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4670     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4672     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4674     doc.SketchManager.InsertSketch True
4675     Set feature = NewestFeature()
4676     Remember "0", feature
4677     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4678     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4680     doc.ClearSelection2 True
4681     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4683     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4685     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4686     Remember "1", feature
4687     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
4688     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4690     doc.ClearSelection2 True
4691     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4693     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
4694     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4695     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4703     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4704     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4706     doc.ClearSelection2 True
4707     StartSketch "XY", Nothing, 0.0#
4708     p = LocalPoint(0.0#, 0.0#, 0.0#)
4709     q = p
4710     p(0) = p(0) - 0.01#
4711     p(1) = p(1) - 0.015#
4712     q(0) = q(0) + 0.01#
4713     q(1) = q(1) + 0.015#
4714     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4715     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4717     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4718     EndEntity
4719     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4720     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4721     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4723     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4725     doc.SketchManager.InsertSketch True
4726     Set feature = NewestFeature()
4727     Remember "0", feature
4728     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4731     doc.ClearSelection2 True
4732     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4734     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4736     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4737     Remember "1", feature
4738     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
4739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4741     doc.ClearSelection2 True
4742     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
4743     If swMajor >= 34 Then
4744         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4746         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4749         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
4751     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4752     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4760     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4761     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4763     doc.ClearSelection2 True
4764     StartSketch "XY", Nothing, 0.0#
4765     p = LocalPoint(0.0#, 0.0#, 0.0#)
4766     q = p
4767     p(0) = p(0) - 0.01#
4768     p(1) = p(1) - 0.015#
4769     q(0) = q(0) + 0.01#
4770     q(1) = q(1) + 0.015#
4771     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4772     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4774     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4775     EndEntity
4776     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4777     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4778     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4780     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4782     doc.SketchManager.InsertSketch True
4783     Set feature = NewestFeature()
4784     Remember "0", feature
4785     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4788     doc.ClearSelection2 True
4789     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4791     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4793     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4794     Remember "1", feature
4795     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
4796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4798     doc.ClearSelection2 True
4799     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
4800     If swMajor >= 34 Then
4801         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4803         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
4806         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
4808     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4809     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4817     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4820     doc.ClearSelection2 True
4821     StartSketch "XY", Nothing, 0.0#
4822     p = LocalPoint(0.0#, 0.0#, 0.0#)
4823     q = p
4824     p(0) = p(0) - 0.01#
4825     p(1) = p(1) - 0.015#
4826     q(0) = q(0) + 0.01#
4827     q(1) = q(1) + 0.015#
4828     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4829     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4831     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4832     EndEntity
4833     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4834     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4835     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4837     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4839     doc.SketchManager.InsertSketch True
4840     Set feature = NewestFeature()
4841     Remember "0", feature
4842     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4845     doc.ClearSelection2 True
4846     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4848     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4850     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4851     Remember "1", feature
4852     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
4853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4855     doc.ClearSelection2 True
4856     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
4857     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4858     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4866     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4867     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4869     doc.ClearSelection2 True
4870     StartSketch "XY", Nothing, 0.0#
4871     p = LocalPoint(0.0#, 0.0#, 0.0#)
4872     q = p
4873     p(0) = p(0) - 0.01#
4874     p(1) = p(1) - 0.015#
4875     q(0) = q(0) + 0.01#
4876     q(1) = q(1) + 0.015#
4877     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4878     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4880     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4881     EndEntity
4882     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4883     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4884     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4886     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4888     doc.SketchManager.InsertSketch True
4889     Set feature = NewestFeature()
4890     Remember "0", feature
4891     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4892     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4894     doc.ClearSelection2 True
4895     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4897     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4899     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4900     Remember "1", feature
4901     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
4902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4904     doc.ClearSelection2 True
4905     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
4906     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
4907     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4915     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4916     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4918     doc.ClearSelection2 True
4919     StartSketch "XY", Nothing, 0.0#
4920     p = LocalPoint(0.0#, 0.0#, 0.0#)
4921     q = p
4922     p(0) = p(0) - 0.01#
4923     p(1) = p(1) - 0.015#
4924     q(0) = q(0) + 0.01#
4925     q(1) = q(1) + 0.015#
4926     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4927     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4929     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4930     EndEntity
4931     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4932     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4933     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4935     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4937     doc.SketchManager.InsertSketch True
4938     Set feature = NewestFeature()
4939     Remember "0", feature
4940     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4943     doc.ClearSelection2 True
4944     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4946     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4948     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4949     Remember "1", feature
4950     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
4951     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4953     doc.ClearSelection2 True
4954     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
4956     doc.InsertFeatureShell 0.0015#, False
4957     Set feature = NewestFeature()
4958     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
4960     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
4961     Remember "2", feature
End Sub

Private Sub Build18()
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
5004     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
5005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5007     doc.ClearSelection2 True
5008     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
5010     doc.InsertFeatureShell 0.002#, False
5011     Set feature = NewestFeature()
5012     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
5014     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
5015     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5026     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5029     doc.ClearSelection2 True
5030     StartSketch "XY", Nothing, 0.0#
5031     p = LocalPoint(0.0#, 0.0#, 0.0#)
5032     q = LocalPoint(0.06#, 0.04#, 0.0#)
5033     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5034     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5036     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5037     EndEntity
5038     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5039     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5040     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5042     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5044     doc.SketchManager.InsertSketch True
5045     Set feature = NewestFeature()
5046     Remember "0", feature
5047     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5048     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5050     doc.ClearSelection2 True
5051     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5053     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5055     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5056     Remember "1", feature
5057     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5060     doc.ClearSelection2 True
5061     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5062     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5064     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5065     Remember "hole", feature
5066     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5069     doc.ClearSelection2 True
5070     Set axis1 = WorldAxis(1, 0, 0)
5071     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5073     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5075     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5077     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5078     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5080     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5082     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5083     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5094     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5097     doc.ClearSelection2 True
5098     StartSketch "XY", Nothing, 0.0#
5099     p = LocalPoint(0.0#, 0.0#, 0.0#)
5100     q = LocalPoint(0.06#, 0.04#, 0.0#)
5101     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5102     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5104     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5105     EndEntity
5106     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5107     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5108     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5110     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5112     doc.SketchManager.InsertSketch True
5113     Set feature = NewestFeature()
5114     Remember "0", feature
5115     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5118     doc.ClearSelection2 True
5119     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5121     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5123     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5124     Remember "1", feature
5125     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5128     doc.ClearSelection2 True
5129     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
5130     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5132     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5133     Remember "hole", feature
5134     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
5135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5137     doc.ClearSelection2 True
5138     Set axis1 = WorldAxis(1, 0, 0)
5139     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5141     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5143     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5145     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5146     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5148     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5150     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
5151     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5160     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5163     doc.ClearSelection2 True
5164     StartSketch "XY", Nothing, 0.0#
5165     p = LocalPoint(0.0#, 0.0#, 0.0#)
5166     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5167     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5169     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5170     EndEntity
5171     Require segment, "Sketch entity creation failed"
5172     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5174     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5176     doc.SketchManager.InsertSketch True
5177     Set feature = NewestFeature()
5178     Remember "0", feature
5179     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5182     doc.ClearSelection2 True
5183     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5185     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5187     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5188     Remember "1", feature
5189     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5192     doc.ClearSelection2 True
5193     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5194     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5196     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5197     Remember "hole", feature
5198     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5201     doc.ClearSelection2 True
5202     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5204     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5206     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5207     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5209     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5211     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
5212     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
5221     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5224     doc.ClearSelection2 True
5225     StartSketch "XY", Nothing, 0.0#
5226     p = LocalPoint(0.0#, 0.0#, 0.0#)
5227     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
5228     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5230     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
5231     EndEntity
5232     Require segment, "Sketch entity creation failed"
5233     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5235     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5237     doc.SketchManager.InsertSketch True
5238     Set feature = NewestFeature()
5239     Remember "0", feature
5240     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5243     doc.ClearSelection2 True
5244     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5246     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5248     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5249     Remember "1", feature
5250     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5251     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5253     doc.ClearSelection2 True
5254     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
5255     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5257     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5258     Remember "hole", feature
5259     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
5260     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5262     doc.ClearSelection2 True
5263     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
5265     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5267     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
5268     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5270     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
5272     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
5273     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5281     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5284     doc.ClearSelection2 True
5285     StartSketch "XY", Nothing, 0.0#
5286     p = LocalPoint(0.0#, 0.0#, 0.0#)
5287     q = p
5288     p(0) = p(0) - 0.01#
5289     p(1) = p(1) - 0.015#
5290     q(0) = q(0) + 0.01#
5291     q(1) = q(1) + 0.015#
5292     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5293     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5295     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5296     EndEntity
5297     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5298     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5299     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5301     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5303     doc.SketchManager.InsertSketch True
5304     Set feature = NewestFeature()
5305     Remember "0", feature
5306     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5309     doc.ClearSelection2 True
5310     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5312     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5314     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5315     Remember "1", feature
5316     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5317     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5319     doc.ClearSelection2 True
5320     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5321     p = LocalPoint(0.0#, 0.015#, 0.005#)
5322     q = p
5323     p(0) = p(0) - 0.0025#
5324     p(1) = p(1) - 0.0025#
5325     q(0) = q(0) + 0.0025#
5326     q(1) = q(1) + 0.0025#
5327     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5328     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5330     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5331     EndEntity
5332     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5333     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5334     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5336     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5338     doc.SketchManager.InsertSketch True
5339     Set feature = NewestFeature()
5340     Remember "boss_profile", feature
5341     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5344     doc.ClearSelection2 True
5345     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5347     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5349     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5350     Remember "boss", feature
5351     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5354     doc.ClearSelection2 True
5355     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5357     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5359     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5360     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5362     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5364     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5365     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5373     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5376     doc.ClearSelection2 True
5377     StartSketch "XY", Nothing, 0.0#
5378     p = LocalPoint(0.0#, 0.0#, 0.0#)
5379     q = p
5380     p(0) = p(0) - 0.01#
5381     p(1) = p(1) - 0.015#
5382     q(0) = q(0) + 0.01#
5383     q(1) = q(1) + 0.015#
5384     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5385     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5387     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5388     EndEntity
5389     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5390     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5391     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5393     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5395     doc.SketchManager.InsertSketch True
5396     Set feature = NewestFeature()
5397     Remember "0", feature
5398     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5399     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5401     doc.ClearSelection2 True
5402     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5404     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5406     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5407     Remember "1", feature
5408     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
5409     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5411     doc.ClearSelection2 True
5412     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
5413     p = LocalPoint(0.0#, 0.015#, 0.005#)
5414     q = p
5415     p(0) = p(0) - 0.003#
5416     p(1) = p(1) - 0.0025#
5417     q(0) = q(0) + 0.003#
5418     q(1) = q(1) + 0.0025#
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
5432     Remember "boss_profile", feature
5433     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
5434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5436     doc.ClearSelection2 True
5437     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5439     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5441     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
5442     Remember "boss", feature
5443     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
5444     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5446     doc.ClearSelection2 True
5447     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
5449     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5451     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5452     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5454     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5456     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5457     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
5466     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
5467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5469     doc.ClearSelection2 True
5470     StartSketch "XY", Nothing, 0.0#
5471     p = LocalPoint(0.0#, 0.0#, 0.0#)
5472     q = LocalPoint(0.03#, 0.0#, 0.0#)
5473     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5474     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5476     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5477     EndEntity
5478     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5480     segment.ConstructionGeometry = False
5481     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5482     p = LocalPoint(0.03#, 0.0#, 0.0#)
5483     q = LocalPoint(0.04#, 0.01#, 0.0#)
5484     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
5485     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
5486     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
5488     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
5489     EndEntity
5490     Require segment, "Sketch entity creation failed"
5491     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
5492     p = LocalPoint(0.04#, 0.01#, 0.0#)
5493     q = LocalPoint(0.04#, 0.03#, 0.0#)
5494     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5495     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5497     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5498     EndEntity
5499     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5501     segment.ConstructionGeometry = False
5502     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5504     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5506     doc.SketchManager.InsertSketch True
5507     Set feature = NewestFeature()
5508     Remember "path", feature
5509     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5512     doc.ClearSelection2 True
5513     StartSketch "YZ", Nothing, 0.0#
5514     p = LocalPoint(0.0#, 0.0#, 0.0#)
5515     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
5516     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5518     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
5519     EndEntity
5520     Require segment, "Sketch entity creation failed"
5521     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5523     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5525     doc.SketchManager.InsertSketch True
5526     Set feature = NewestFeature()
5527     Remember "profile", feature
5528     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5531     doc.ClearSelection2 True
5532     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5534     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5535     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5537     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5539     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5540     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
5549     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
5550     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5552     doc.ClearSelection2 True
5553     StartSketch "XY", Nothing, 0.0#
5554     p = LocalPoint(0.0#, 0.0#, 0.0#)
5555     q = LocalPoint(0.03#, 0.0#, 0.0#)
5556     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5557     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5559     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5560     EndEntity
5561     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5563     segment.ConstructionGeometry = False
5564     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5565     p = LocalPoint(0.03#, 0.0#, 0.0#)
5566     q = LocalPoint(0.04#, 0.01#, 0.0#)
5567     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
5568     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
5569     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
5571     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
5572     EndEntity
5573     Require segment, "Sketch entity creation failed"
5574     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
5575     p = LocalPoint(0.04#, 0.01#, 0.0#)
5576     q = LocalPoint(0.04#, 0.03#, 0.0#)
5577     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5578     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5580     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5581     EndEntity
5582     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5584     segment.ConstructionGeometry = False
5585     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5587     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5589     doc.SketchManager.InsertSketch True
5590     Set feature = NewestFeature()
5591     Remember "path", feature
5592     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5595     doc.ClearSelection2 True
5596     StartSketch "YZ", Nothing, 0.0#
5597     p = LocalPoint(0.0#, 0.0#, 0.0#)
5598     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
5599     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5601     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
5602     EndEntity
5603     Require segment, "Sketch entity creation failed"
5604     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5606     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5608     doc.SketchManager.InsertSketch True
5609     Set feature = NewestFeature()
5610     Remember "profile", feature
5611     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
5612     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5614     doc.ClearSelection2 True
5615     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5617     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
5618     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5620     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
5622     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
5623     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5632     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
5633     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5635     doc.ClearSelection2 True
5636     StartSketch "XY", Nothing, 0.0#
5637     p = LocalPoint(0.0#, 0.0#, 0.0#)
5638     q = p
5639     p(0) = p(0) - 0.01#
5640     p(1) = p(1) - 0.01#
5641     q(0) = q(0) + 0.01#
5642     q(1) = q(1) + 0.01#
5643     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5644     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5646     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5647     EndEntity
5648     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5649     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5650     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5652     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5654     doc.SketchManager.InsertSketch True
5655     Set feature = NewestFeature()
5656     Remember "bottom", feature
5657     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
5658     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5660     doc.ClearSelection2 True
5661     StartSketch "XY", Nothing, 0.03#
5662     p = LocalPoint(0.0#, 0.0#, 0.03#)
5663     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5664     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5666     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5667     EndEntity
5668     Require segment, "Sketch entity creation failed"
5669     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5671     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5673     doc.SketchManager.InsertSketch True
5674     Set feature = NewestFeature()
5675     Remember "top", feature
5676     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
5677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5679     doc.ClearSelection2 True
5680     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5682     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
5683     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5685     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
5687     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
5688     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5697     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
5698     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5700     doc.ClearSelection2 True
5701     StartSketch "XY", Nothing, 0.0#
5702     p = LocalPoint(0.0#, 0.0#, 0.0#)
5703     q = p
5704     p(0) = p(0) - 0.01#
5705     p(1) = p(1) - 0.01#
5706     q(0) = q(0) + 0.01#
5707     q(1) = q(1) + 0.01#
5708     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5709     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5711     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5712     EndEntity
5713     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5714     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5715     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5717     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5719     doc.SketchManager.InsertSketch True
5720     Set feature = NewestFeature()
5721     Remember "bottom", feature
5722     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
5723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5725     doc.ClearSelection2 True
5726     StartSketch "XY", Nothing, 0.04#
5727     p = LocalPoint(0.0#, 0.0#, 0.04#)
5728     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5729     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5731     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5732     EndEntity
5733     Require segment, "Sketch entity creation failed"
5734     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5736     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5738     doc.SketchManager.InsertSketch True
5739     Set feature = NewestFeature()
5740     Remember "top", feature
5741     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
5742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5744     doc.ClearSelection2 True
5745     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5747     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
5748     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5750     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
5752     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
5753     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
5762     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
5763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5765     doc.ClearSelection2 True
5766     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
5768     Set feature = doc.FirstFeature()
5769     Remember "0", feature
5770     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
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
5788     Set widthDimension = lastDimension
5789     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5791     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5793     doc.SketchManager.InsertSketch True
5794     Set feature = NewestFeature()
5795     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
5796     Set widthDimension = Nothing
5797     Remember "1", feature
5798     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5801     doc.ClearSelection2 True
5802     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5804     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5806     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5807     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
5809     Set display = feature.GetFirstDisplayDimension()
5810     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
5812     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
5813     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
5822     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
5823     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5825     doc.ClearSelection2 True
5826     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
5828     Set feature = doc.FirstFeature()
5829     Remember "0", feature
5830     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
5831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5833     doc.ClearSelection2 True
5834     StartSketch "XY", Nothing, 0.0#
5835     p = LocalPoint(0.0#, 0.0#, 0.0#)
5836     q = p
5837     p(0) = p(0) - 0.0125#
5838     p(1) = p(1) - 0.015#
5839     q(0) = q(0) + 0.0125#
5840     q(1) = q(1) + 0.015#
5841     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5842     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5844     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5845     EndEntity
5846     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5847     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5848     Set widthDimension = lastDimension
5849     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5851     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5853     doc.SketchManager.InsertSketch True
5854     Set feature = NewestFeature()
5855     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
5856     Set widthDimension = Nothing
5857     Remember "1", feature
5858     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5861     doc.ClearSelection2 True
5862     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5864     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5866     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5867     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
5869     Set display = feature.GetFirstDisplayDimension()
5870     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
5872     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
5873     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
5880     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
5881     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5883     doc.ClearSelection2 True
5884     StartSketch "XY", Nothing, 0.015#
5885     p = LocalPoint(0.0#, 0.0#, 0.015#)
5886     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5887     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5889     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5890     EndEntity
5891     Require segment, "Sketch entity creation failed"
5892     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5894     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5896     doc.SketchManager.InsertSketch True
5897     Set feature = NewestFeature()
5898     Remember "0", feature
5899     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5900     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5902     doc.ClearSelection2 True
5903     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5905     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5907     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5908     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
5915     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
5916     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5918     doc.ClearSelection2 True
5919     StartSketch "XY", Nothing, 0.02#
5920     p = LocalPoint(0.0#, 0.0#, 0.02#)
5921     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
5922     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5924     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
5925     EndEntity
5926     Require segment, "Sketch entity creation failed"
5927     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5929     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5931     doc.SketchManager.InsertSketch True
5932     Set feature = NewestFeature()
5933     Remember "0", feature
5934     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5935     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5937     doc.ClearSelection2 True
5938     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5940     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5942     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5943     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
5951     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
5952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5954     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5956     doc.SketchManager.Insert3DSketch True
5957     p = Array(0.0#, 0.0#, 0.0#)
5958     q = Array(0.02#, 0.0#, 0.0#)
5959     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5960     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5962     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5963     EndEntity
5964     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5966     segment.ConstructionGeometry = False
5967     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
5968     p = Array(0.02#, 0.0#, 0.0#)
5969     q = Array(0.02#, 0.02#, 0.01#)
5970     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5971     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
5973     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
5974     EndEntity
5975     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
5977     segment.ConstructionGeometry = False
5978     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5980     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
5982     doc.SketchManager.Insert3DSketch True
5983     Set feature = NewestFeature()
5984     Remember "path", feature
5985     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
5986     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5988     doc.ClearSelection2 True
5989     StartSketch "YZ", Nothing, 0.0#
5990     p = LocalPoint(0.0#, 0.0#, 0.0#)
5991     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
5992     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5994     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
5995     EndEntity
5996     Require segment, "Sketch entity creation failed"
5997     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5999     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6001     doc.SketchManager.InsertSketch True
6002     Set feature = NewestFeature()
6003     Remember "profile", feature
6004     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6007     doc.ClearSelection2 True
6008     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6010     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6011     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6013     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6015     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6016     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
6024     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
6025     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6027     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6029     doc.SketchManager.Insert3DSketch True
6030     p = Array(0.0#, 0.0#, 0.0#)
6031     q = Array(0.02#, 0.0#, 0.0#)
6032     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6033     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6035     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6036     EndEntity
6037     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6039     segment.ConstructionGeometry = False
6040     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6041     p = Array(0.02#, 0.0#, 0.0#)
6042     q = Array(0.02#, 0.02#, 0.015#)
6043     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6044     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6046     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6047     EndEntity
6048     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6050     segment.ConstructionGeometry = False
6051     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6053     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
6055     doc.SketchManager.Insert3DSketch True
6056     Set feature = NewestFeature()
6057     Remember "path", feature
6058     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
6059     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6061     doc.ClearSelection2 True
6062     StartSketch "YZ", Nothing, 0.0#
6063     p = LocalPoint(0.0#, 0.0#, 0.0#)
6064     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
6065     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6067     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
6068     EndEntity
6069     Require segment, "Sketch entity creation failed"
6070     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6072     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6074     doc.SketchManager.InsertSketch True
6075     Set feature = NewestFeature()
6076     Remember "profile", feature
6077     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
6078     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6080     doc.ClearSelection2 True
6081     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6083     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
6084     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6086     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
6088     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
6089     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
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
6133     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6136     doc.ClearSelection2 True
6137     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6139     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6141     doc.GraphicsRedraw2
6142     Set feature = lastFeature
6143     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6152     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6153     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6155     doc.ClearSelection2 True
6156     StartSketch "XY", Nothing, 0.0#
6157     p = LocalPoint(0.0#, 0.0#, 0.0#)
6158     q = p
6159     p(0) = p(0) - 0.01#
6160     p(1) = p(1) - 0.015#
6161     q(0) = q(0) + 0.01#
6162     q(1) = q(1) + 0.015#
6163     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6164     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6166     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6167     EndEntity
6168     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6169     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6170     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6172     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6174     doc.SketchManager.InsertSketch True
6175     Set feature = NewestFeature()
6176     Remember "0", feature
6177     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6178     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6180     doc.ClearSelection2 True
6181     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6183     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6185     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6186     Remember "1", feature
6187     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
6188     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6190     doc.ClearSelection2 True
6191     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6193     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6195     doc.GraphicsRedraw2
6196     Set feature = lastFeature
6197     Remember "2", feature
6198     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
6199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6201     doc.ClearSelection2 True
6202     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6204     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6206     doc.GraphicsRedraw2
6207     Set feature = lastFeature
6208     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
6215     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6218     doc.ClearSelection2 True
6219     StartSketch "XY", Nothing, 0.0#
6220     p = LocalPoint(0.0#, 0.0#, 0.0#)
6221     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
6222     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
6224     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
6225     EndEntity
6226     Require segment, "Sketch entity creation failed"
6227     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6229     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6231     doc.SketchManager.InsertSketch True
6232     Set feature = NewestFeature()
6233     Remember "0", feature
6234     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6235     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6237     doc.ClearSelection2 True
6238     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6240     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6242     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6243     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6251     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6252     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6254     doc.ClearSelection2 True
6255     StartSketch "XY", Nothing, 0.0#
6256     p = LocalPoint(0.0#, 0.0#, 0.0#)
6257     q = LocalPoint(0.1#, 0.06#, 0.0#)
6258     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6259     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6261     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6262     EndEntity
6263     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6264     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6265     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6267     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6269     doc.SketchManager.InsertSketch True
6270     Set feature = NewestFeature()
6271     Remember "0", feature
6272     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6275     doc.ClearSelection2 True
6276     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6277     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6285     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6286     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6288     doc.ClearSelection2 True
6289     StartSketch "XY", Nothing, 0.0#
6290     p = LocalPoint(0.0#, 0.0#, 0.0#)
6291     q = LocalPoint(0.1#, 0.06#, 0.0#)
6292     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6293     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6295     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6296     EndEntity
6297     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6298     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6299     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6301     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6303     doc.SketchManager.InsertSketch True
6304     Set feature = NewestFeature()
6305     Remember "0", feature
6306     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6307     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6309     doc.ClearSelection2 True
6310     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
6311     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6320     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6321     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6323     doc.ClearSelection2 True
6324     StartSketch "XY", Nothing, 0.0#
6325     p = LocalPoint(0.0#, 0.0#, 0.0#)
6326     q = LocalPoint(0.1#, 0.06#, 0.0#)
6327     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6328     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6330     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6331     EndEntity
6332     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6333     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6334     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6336     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6338     doc.SketchManager.InsertSketch True
6339     Set feature = NewestFeature()
6340     Remember "0", feature
6341     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6342     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6344     doc.ClearSelection2 True
6345     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6346     Remember "1", feature
6347     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6350     doc.ClearSelection2 True
6351     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6352     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6353     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6362     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6365     doc.ClearSelection2 True
6366     StartSketch "XY", Nothing, 0.0#
6367     p = LocalPoint(0.0#, 0.0#, 0.0#)
6368     q = LocalPoint(0.1#, 0.06#, 0.0#)
6369     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6370     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6372     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6373     EndEntity
6374     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6375     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6376     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6378     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6380     doc.SketchManager.InsertSketch True
6381     Set feature = NewestFeature()
6382     Remember "0", feature
6383     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6386     doc.ClearSelection2 True
6387     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6388     Remember "1", feature
6389     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6390     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6392     doc.ClearSelection2 True
6393     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6394     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6395     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6404     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6405     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6407     doc.ClearSelection2 True
6408     StartSketch "XY", Nothing, 0.0#
6409     p = LocalPoint(0.0#, 0.0#, 0.0#)
6410     q = LocalPoint(0.1#, 0.06#, 0.0#)
6411     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6412     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6414     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6415     EndEntity
6416     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6417     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6418     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6420     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6422     doc.SketchManager.InsertSketch True
6423     Set feature = NewestFeature()
6424     Remember "0", feature
6425     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6426     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6428     doc.ClearSelection2 True
6429     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6430     Remember "1", feature
6431     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6432     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6434     doc.ClearSelection2 True
6435     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6436     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6437     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6446     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6449     doc.ClearSelection2 True
6450     StartSketch "XY", Nothing, 0.0#
6451     p = LocalPoint(0.0#, 0.0#, 0.0#)
6452     q = LocalPoint(0.1#, 0.06#, 0.0#)
6453     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6454     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6456     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6457     EndEntity
6458     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6459     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6460     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6462     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6464     doc.SketchManager.InsertSketch True
6465     Set feature = NewestFeature()
6466     Remember "0", feature
6467     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6470     doc.ClearSelection2 True
6471     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6472     Remember "1", feature
6473     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6474     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6476     doc.ClearSelection2 True
6477     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6478     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6479     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6488     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6491     doc.ClearSelection2 True
6492     StartSketch "XY", Nothing, 0.0#
6493     p = LocalPoint(0.0#, 0.0#, 0.0#)
6494     q = LocalPoint(0.1#, 0.06#, 0.0#)
6495     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6496     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6498     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6499     EndEntity
6500     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6501     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6502     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6504     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6506     doc.SketchManager.InsertSketch True
6507     Set feature = NewestFeature()
6508     Remember "0", feature
6509     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6510     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6512     doc.ClearSelection2 True
6513     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6514     Remember "1", feature
6515     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6516     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6518     doc.ClearSelection2 True
6519     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6520     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
6521     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
6531     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6534     doc.ClearSelection2 True
6535     StartSketch "XY", Nothing, 0.0#
6536     p = LocalPoint(0.0#, 0.0#, 0.0#)
6537     q = LocalPoint(0.1#, 0.06#, 0.0#)
6538     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6539     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6541     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6542     EndEntity
6543     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6544     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6545     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6547     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6549     doc.SketchManager.InsertSketch True
6550     Set feature = NewestFeature()
6551     Remember "0", feature
6552     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6555     doc.ClearSelection2 True
6556     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6557     Remember "1", feature
6558     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6559     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6561     doc.ClearSelection2 True
6562     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6563     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
6564     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6565     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
6575     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6576     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6578     doc.ClearSelection2 True
6579     StartSketch "XY", Nothing, 0.0#
6580     p = LocalPoint(0.0#, 0.0#, 0.0#)
6581     q = LocalPoint(0.1#, 0.06#, 0.0#)
6582     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6583     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6585     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6586     EndEntity
6587     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6588     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6589     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6591     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6593     doc.SketchManager.InsertSketch True
6594     Set feature = NewestFeature()
6595     Remember "0", feature
6596     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6597     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6599     doc.ClearSelection2 True
6600     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6601     Remember "1", feature
6602     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6605     doc.ClearSelection2 True
6606     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6607     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
6608     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6609     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6618     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6621     doc.ClearSelection2 True
6622     StartSketch "XY", Nothing, 0.0#
6623     p = LocalPoint(0.0#, 0.0#, 0.0#)
6624     q = LocalPoint(0.1#, 0.06#, 0.0#)
6625     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6626     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6628     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6629     EndEntity
6630     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6631     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6632     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6634     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6636     doc.SketchManager.InsertSketch True
6637     Set feature = NewestFeature()
6638     Remember "0", feature
6639     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6640     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6642     doc.ClearSelection2 True
6643     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6644     Remember "1", feature
6645     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6648     doc.ClearSelection2 True
6649     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6650     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
6651     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6664     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6665     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6667     doc.ClearSelection2 True
6668     StartSketch "XY", Nothing, 0.0#
6669     p = LocalPoint(0.0#, 0.0#, 0.0#)
6670     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
6684     Remember "0", feature
6685     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6688     doc.ClearSelection2 True
6689     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6690     Remember "1", feature
6691     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6692     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6694     doc.ClearSelection2 True
6695     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6696     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6697     Set flangeEdges(0) = segment
6698     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6699     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6700     Set flangeEdges(1) = segment
6701     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6702     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6703     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
6704     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6713     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6714     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6716     doc.ClearSelection2 True
6717     StartSketch "XY", Nothing, 0.0#
6718     p = LocalPoint(0.0#, 0.0#, 0.0#)
6719     q = LocalPoint(0.1#, 0.06#, 0.0#)
6720     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6721     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6723     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6724     EndEntity
6725     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6726     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6727     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6729     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6731     doc.SketchManager.InsertSketch True
6732     Set feature = NewestFeature()
6733     Remember "0", feature
6734     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6735     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6737     doc.ClearSelection2 True
6738     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6739     Remember "1", feature
6740     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6743     doc.ClearSelection2 True
6744     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6745     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6746     Set flangeEdges(0) = segment
6747     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6748     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6749     Set flangeEdges(1) = segment
6750     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6751     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6752     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
6753     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6762     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6765     doc.ClearSelection2 True
6766     StartSketch "XY", Nothing, 0.0#
6767     p = LocalPoint(0.0#, 0.0#, 0.0#)
6768     q = LocalPoint(0.1#, 0.06#, 0.0#)
6769     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6770     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6772     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6773     EndEntity
6774     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6775     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6776     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6778     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6780     doc.SketchManager.InsertSketch True
6781     Set feature = NewestFeature()
6782     Remember "0", feature
6783     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6786     doc.ClearSelection2 True
6787     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6788     Remember "1", feature
6789     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6792     doc.ClearSelection2 True
6793     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6794     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6795     Set flangeEdges(0) = segment
6796     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6797     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6798     Set flangeEdges(1) = segment
6799     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6800     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6801     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
6802     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6811     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6814     doc.ClearSelection2 True
6815     StartSketch "XY", Nothing, 0.0#
6816     p = LocalPoint(0.0#, 0.0#, 0.0#)
6817     q = LocalPoint(0.1#, 0.06#, 0.0#)
6818     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6819     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6821     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6822     EndEntity
6823     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6824     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6825     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6827     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6829     doc.SketchManager.InsertSketch True
6830     Set feature = NewestFeature()
6831     Remember "0", feature
6832     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6835     doc.ClearSelection2 True
6836     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6837     Remember "1", feature
6838     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6839     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6841     doc.ClearSelection2 True
6842     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6843     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6844     Set flangeEdges(0) = segment
6845     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6846     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6847     Set flangeEdges(1) = segment
6848     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6849     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6850     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
6851     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6860     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6863     doc.ClearSelection2 True
6864     StartSketch "XY", Nothing, 0.0#
6865     p = LocalPoint(0.0#, 0.0#, 0.0#)
6866     q = LocalPoint(0.1#, 0.06#, 0.0#)
6867     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6868     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6870     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6871     EndEntity
6872     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6873     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6874     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6876     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6878     doc.SketchManager.InsertSketch True
6879     Set feature = NewestFeature()
6880     Remember "0", feature
6881     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6882     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6884     doc.ClearSelection2 True
6885     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6886     Remember "1", feature
6887     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6890     doc.ClearSelection2 True
6891     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6892     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6893     Set flangeEdges(0) = segment
6894     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6895     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6896     Set flangeEdges(1) = segment
6897     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6898     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
6899     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
6900     Remember "2", feature
End Sub

Private Sub Build54()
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
6936     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6939     doc.ClearSelection2 True
6940     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6941     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6942     Set flangeEdges(0) = segment
6943     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6944     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6945     Set flangeEdges(1) = segment
6946     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6947     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
6948     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
6949     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6958     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6959     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6961     doc.ClearSelection2 True
6962     StartSketch "XY", Nothing, 0.0#
6963     p = LocalPoint(0.0#, 0.0#, 0.0#)
6964     q = LocalPoint(0.1#, 0.06#, 0.0#)
6965     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6966     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6968     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6969     EndEntity
6970     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6971     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6972     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6974     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6976     doc.SketchManager.InsertSketch True
6977     Set feature = NewestFeature()
6978     Remember "0", feature
6979     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6980     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6982     doc.ClearSelection2 True
6983     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6984     Remember "1", feature
6985     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6986     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6988     doc.ClearSelection2 True
6989     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6990     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6991     Remember "2", feature
6992     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6993     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6995     doc.ClearSelection2 True
6996     p = Array(0.05#, 0.06#, 0.022#)
6997     p(2) = FlangeTop(p(2), 2, 1)
6998     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1)
6999     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7008     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7011     doc.ClearSelection2 True
7012     StartSketch "XY", Nothing, 0.0#
7013     p = LocalPoint(0.0#, 0.0#, 0.0#)
7014     q = LocalPoint(0.1#, 0.06#, 0.0#)
7015     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7016     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7018     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7019     EndEntity
7020     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7021     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7022     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7024     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7026     doc.SketchManager.InsertSketch True
7027     Set feature = NewestFeature()
7028     Remember "0", feature
7029     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7030     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7032     doc.ClearSelection2 True
7033     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7034     Remember "1", feature
7035     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7038     doc.ClearSelection2 True
7039     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7040     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7041     Remember "2", feature
7042     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7045     doc.ClearSelection2 True
7046     p = Array(0.05#, 0.06#, 0.022#)
7047     p(2) = FlangeTop(p(2), 2, 1)
7048     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1)
7049     Remember "3", feature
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
7070     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7071     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7073     doc.ClearSelection2 True
7074     StartSketch "XY", Nothing, 0.0#
7075     p = LocalPoint(0.0#, 0.0#, 0.0#)
7076     q = LocalPoint(0.1#, 0.06#, 0.0#)
7077     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7078     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7080     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7081     EndEntity
7082     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7083     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7084     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7086     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7088     doc.SketchManager.InsertSketch True
7089     Set feature = NewestFeature()
7090     Remember "0", feature
7091     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7092     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7094     doc.ClearSelection2 True
7095     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7096     Remember "1", feature
7097     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7100     doc.ClearSelection2 True
7101     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7102     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7103     Remember "2", feature
7104     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7105     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7107     doc.ClearSelection2 True
7108     p = Array(0.05#, 0.06#, 0.022#)
7109     p(2) = FlangeTop(p(2), 2, 1)
7110     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1)
7111     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7120     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7123     doc.ClearSelection2 True
7124     StartSketch "XY", Nothing, 0.0#
7125     p = LocalPoint(0.0#, 0.0#, 0.0#)
7126     q = LocalPoint(0.1#, 0.06#, 0.0#)
7127     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7128     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7130     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7131     EndEntity
7132     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7133     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7134     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7136     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7138     doc.SketchManager.InsertSketch True
7139     Set feature = NewestFeature()
7140     Remember "0", feature
7141     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7144     doc.ClearSelection2 True
7145     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7146     Remember "1", feature
7147     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7150     doc.ClearSelection2 True
7151     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7152     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
7153     Remember "2", feature
7154     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7157     doc.ClearSelection2 True
7158     p = Array(0.05#, 0.06#, 0.022#)
7159     p(2) = FlangeTop(p(2), 2, 1)
7160     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1)
7161     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7170     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7171     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7173     doc.ClearSelection2 True
7174     StartSketch "XY", Nothing, 0.0#
7175     p = LocalPoint(0.0#, 0.0#, 0.0#)
7176     q = LocalPoint(0.1#, 0.06#, 0.0#)
7177     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7178     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7180     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7181     EndEntity
7182     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7183     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7184     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7186     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7188     doc.SketchManager.InsertSketch True
7189     Set feature = NewestFeature()
7190     Remember "0", feature
7191     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7192     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7194     doc.ClearSelection2 True
7195     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7196     Remember "1", feature
7197     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7198     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7200     doc.ClearSelection2 True
7201     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
7202     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7203     Set flangeEdges(0) = segment
7204     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7205     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
7206     Set flangeEdges(1) = segment
7207     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
7208     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
7209     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
7210     Remember "2", feature
7211     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7212     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7214     doc.ClearSelection2 True
7215     Set feature = FoldedFlatPattern()
7216     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7225     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7226     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7228     doc.ClearSelection2 True
7229     StartSketch "XY", Nothing, 0.0#
7230     p = LocalPoint(0.0#, 0.0#, 0.0#)
7231     q = LocalPoint(0.1#, 0.06#, 0.0#)
7232     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7233     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7235     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7236     EndEntity
7237     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7238     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7239     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7241     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7243     doc.SketchManager.InsertSketch True
7244     Set feature = NewestFeature()
7245     Remember "0", feature
7246     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7249     doc.ClearSelection2 True
7250     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7251     Remember "1", feature
7252     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7255     doc.ClearSelection2 True
7256     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7257     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
7258     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7267     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7270     doc.ClearSelection2 True
7271     StartSketch "XY", Nothing, 0.0#
7272     p = LocalPoint(0.0#, 0.0#, 0.0#)
7273     q = LocalPoint(0.1#, 0.06#, 0.0#)
7274     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7275     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7277     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7278     EndEntity
7279     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7280     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7281     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7283     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7285     doc.SketchManager.InsertSketch True
7286     Set feature = NewestFeature()
7287     Remember "0", feature
7288     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7289     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7291     doc.ClearSelection2 True
7292     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7293     Remember "1", feature
7294     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7297     doc.ClearSelection2 True
7298     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7299     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7300     Remember "2", feature
End Sub

Private Sub Build65()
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
7336     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7339     doc.ClearSelection2 True
7340     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7341     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
7342     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7351     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7352     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7354     doc.ClearSelection2 True
7355     StartSketch "XY", Nothing, 0.0#
7356     p = LocalPoint(0.0#, 0.0#, 0.0#)
7357     q = LocalPoint(0.1#, 0.06#, 0.0#)
7358     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7359     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7361     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7362     EndEntity
7363     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7364     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7365     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7367     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7369     doc.SketchManager.InsertSketch True
7370     Set feature = NewestFeature()
7371     Remember "0", feature
7372     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7375     doc.ClearSelection2 True
7376     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7377     Remember "1", feature
7378     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7379     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7381     doc.ClearSelection2 True
7382     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
7383     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
7384     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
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
7419     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7422     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7424     doc.ClearSelection2 True
7425     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7426     Set feature = BreakCornerFeature(0.003#)
7427     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7435     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7436     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7438     doc.ClearSelection2 True
7439     StartSketch "XY", Nothing, 0.0#
7440     p = LocalPoint(0.0#, 0.0#, 0.0#)
7441     q = LocalPoint(0.1#, 0.06#, 0.0#)
7442     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7443     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7445     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7446     EndEntity
7447     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7448     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7449     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7451     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7453     doc.SketchManager.InsertSketch True
7454     Set feature = NewestFeature()
7455     Remember "0", feature
7456     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7457     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7459     doc.ClearSelection2 True
7460     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7461     Remember "1", feature
7462     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7465     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7467     doc.ClearSelection2 True
7468     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
7469     Set feature = BreakCornerFeature(0.005#)
7470     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
7478     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7481     doc.ClearSelection2 True
7482     StartSketch "XY", Nothing, 0.0#
7483     p = LocalPoint(0.0#, 0.0#, 0.0#)
7484     q = LocalPoint(0.1#, 0.06#, 0.0#)
7485     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7486     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7488     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7489     EndEntity
7490     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7491     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7492     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7494     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7496     doc.SketchManager.InsertSketch True
7497     Set feature = NewestFeature()
7498     Remember "0", feature
7499     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7500     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7502     doc.ClearSelection2 True
7503     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7504     Remember "1", feature
7505     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7508     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7510     doc.ClearSelection2 True
7511     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
7512     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
7513     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
7514     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
7515     Set feature = BreakCornerFeature(0.003#)
7516     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7525     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7528     doc.ClearSelection2 True
7529     StartSketch "XY", Nothing, 0.0#
7530     p = LocalPoint(0.0#, 0.0#, 0.0#)
7531     q = LocalPoint(0.1#, 0.06#, 0.0#)
7532     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7533     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7535     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7536     EndEntity
7537     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7538     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7539     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7541     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7543     doc.SketchManager.InsertSketch True
7544     Set feature = NewestFeature()
7545     Remember "0", feature
7546     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7547     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7549     doc.ClearSelection2 True
7550     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7551     Remember "1", feature
7552     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7555     doc.ClearSelection2 True
7556     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7557     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7559     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7560     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7571     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7574     doc.ClearSelection2 True
7575     StartSketch "XY", Nothing, 0.0#
7576     p = LocalPoint(0.0#, 0.0#, 0.0#)
7577     q = LocalPoint(0.1#, 0.06#, 0.0#)
7578     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7579     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7581     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7582     EndEntity
7583     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7584     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7585     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7587     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7589     doc.SketchManager.InsertSketch True
7590     Set feature = NewestFeature()
7591     Remember "0", feature
7592     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7595     doc.ClearSelection2 True
7596     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7597     Remember "1", feature
7598     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7601     doc.ClearSelection2 True
7602     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7603     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7605     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7606     Remember "hole", feature
7607     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7610     doc.ClearSelection2 True
7611     Set axis1 = WorldAxis(1, 0, 0)
7612     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7614     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7616     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7618     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7619     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7621     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7623     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
7624     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7635     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7638     doc.ClearSelection2 True
7639     StartSketch "XY", Nothing, 0.0#
7640     p = LocalPoint(0.0#, 0.0#, 0.0#)
7641     q = LocalPoint(0.1#, 0.06#, 0.0#)
7642     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7643     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7645     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7646     EndEntity
7647     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7648     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7649     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7651     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7653     doc.SketchManager.InsertSketch True
7654     Set feature = NewestFeature()
7655     Remember "0", feature
7656     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7657     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7659     doc.ClearSelection2 True
7660     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7661     Remember "1", feature
7662     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7663     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7665     doc.ClearSelection2 True
7666     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7667     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7669     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7670     Remember "hole", feature
7671     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7672     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7674     doc.ClearSelection2 True
7675     Set axis1 = WorldAxis(1, 0, 0)
7676     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7678     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7680     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7682     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7683     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7685     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7687     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
7688     Remember "pattern", feature
7689     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
7690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7692     doc.ClearSelection2 True
7693     Set feature = ReferencePlane("YZ", 0.05#)
7694     Remember "4", feature
7695     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
7696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7698     doc.ClearSelection2 True
7699     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
7701     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7703     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7704     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7706     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
7707     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7709     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7711     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7712     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
7723     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
7724     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7726     doc.ClearSelection2 True
7727     StartSketch "XY", Nothing, 0.0#
7728     p = LocalPoint(0.0#, 0.0#, 0.0#)
7729     q = LocalPoint(0.1#, 0.06#, 0.0#)
7730     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7731     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
7733     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
7734     EndEntity
7735     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
7736     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
7737     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
7739     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7741     doc.SketchManager.InsertSketch True
7742     Set feature = NewestFeature()
7743     Remember "0", feature
7744     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7747     doc.ClearSelection2 True
7748     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
7749     Remember "1", feature
7750     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7753     doc.ClearSelection2 True
7754     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
7755     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7757     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7758     Remember "hole", feature
7759     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
7760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7762     doc.ClearSelection2 True
7763     Set axis1 = WorldAxis(1, 0, 0)
7764     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7766     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7768     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7770     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
7771     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7773     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7775     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
7776     Remember "pattern", feature
7777     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
7778     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7780     doc.ClearSelection2 True
7781     Set feature = ReferencePlane("YZ", 0.05#)
7782     Remember "4", feature
7783     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
7784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7786     doc.ClearSelection2 True
7787     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
7789     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7791     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
7792     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7794     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
7795     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7797     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
7799     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
7800     Remember "5", feature
7801     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
7802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7804     doc.ClearSelection2 True
7805     Set feature = FoldedFlatPattern()
7806     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
7812     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7813     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7815     doc.ClearSelection2 True
7816     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7817     Set feature = InsertComponent("P01a", "block", transform, True)
7818     Remember "0", feature
7819     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7820     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7822     doc.ClearSelection2 True
7823     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7824     Set feature = InsertComponent("P02a", "ring", transform, False)
7825     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
7831     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7834     doc.ClearSelection2 True
7835     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7836     Set feature = InsertComponent("P01a", "block", transform, True)
7837     Remember "0", feature
7838     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7839     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7841     doc.ClearSelection2 True
7842     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7843     Set feature = InsertComponent("P02a", "ring", transform, False)
7844     Remember "1", feature
7845     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
7846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7848     doc.ClearSelection2 True
7849     Set feature = components("block")
7850     Ground feature, False
7851     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
7857     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7860     doc.ClearSelection2 True
7861     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7862     Set feature = InsertComponent("P01a", "block", transform, True)
7863     Remember "0", feature
7864     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7865     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7867     doc.ClearSelection2 True
7868     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7869     Set feature = InsertComponent("P02a", "ring", transform, False)
7870     Remember "1", feature
7871     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
7872     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7874     doc.ClearSelection2 True
7875     Set feature = components("ring")
7876     Ground feature, True
7877     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
7883     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7886     doc.ClearSelection2 True
7887     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7888     Set feature = InsertComponent("P01a", "block", transform, True)
7889     Remember "0", feature
7890     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7893     doc.ClearSelection2 True
7894     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7895     Set feature = InsertComponent("P02a", "ring", transform, False)
7896     Remember "1", feature
7897     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
7898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7900     doc.ClearSelection2 True
7901     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
7903     feature.Visible = 0
7904     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
7910     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7913     doc.ClearSelection2 True
7914     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7915     Set feature = InsertComponent("P01a", "block", transform, True)
7916     Remember "0", feature
7917     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7918     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7920     doc.ClearSelection2 True
7921     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7922     Set feature = InsertComponent("P02a", "ring", transform, False)
7923     Remember "1", feature
7924     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
7925     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7927     doc.ClearSelection2 True
7928     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
7930     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
7931     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
7937     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7938     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7940     doc.ClearSelection2 True
7941     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7942     Set feature = InsertComponent("P01a", "block", transform, True)
7943     Remember "0", feature
7944     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7947     doc.ClearSelection2 True
7948     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7949     Set feature = InsertComponent("P02a", "ring", transform, False)
7950     Remember "1", feature
7951     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7954     doc.ClearSelection2 True
7955     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
7957     doc.ClearSelection2 True
7958     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7959     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
7960     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7961     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
7967     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7968     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7970     doc.ClearSelection2 True
7971     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7972     Set feature = InsertComponent("P01a", "block", transform, True)
7973     Remember "0", feature
7974     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7977     doc.ClearSelection2 True
7978     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7979     Set feature = InsertComponent("P02a", "ring", transform, False)
7980     Remember "1", feature
7981     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7984     doc.ClearSelection2 True
7985     callInputs = "mate mate a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
7987     doc.ClearSelection2 True
7988     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
7989     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
7990     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7991     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
7997     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7998     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8000     doc.ClearSelection2 True
8001     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8002     Set feature = InsertComponent("P01a", "block", transform, True)
8003     Remember "0", feature
8004     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8005     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8007     doc.ClearSelection2 True
8008     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8009     Set feature = InsertComponent("P02a", "ring", transform, False)
8010     Remember "1", feature
8011     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8014     doc.ClearSelection2 True
8015     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8017     doc.ClearSelection2 True
8018     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8019     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8020     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8021     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
8027     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8030     doc.ClearSelection2 True
8031     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8032     Set feature = InsertComponent("P01a", "block", transform, True)
8033     Remember "0", feature
8034     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8037     doc.ClearSelection2 True
8038     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8039     Set feature = InsertComponent("P02a", "ring", transform, False)
8040     Remember "1", feature
8041     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8042     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8044     doc.ClearSelection2 True
8045     callInputs = "mate flush a={""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}} b={""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8047     doc.ClearSelection2 True
8048     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
8049     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
8050     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8051     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
8057     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8058     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8060     doc.ClearSelection2 True
8061     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8062     Set feature = InsertComponent("P01a", "block", transform, True)
8063     Remember "0", feature
8064     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8065     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8067     doc.ClearSelection2 True
8068     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8069     Set feature = InsertComponent("P02a", "ring", transform, False)
8070     Remember "1", feature
8071     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8074     doc.ClearSelection2 True
8075     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8077     doc.ClearSelection2 True
8078     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8079     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8080     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
8081     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
8087     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8090     doc.ClearSelection2 True
8091     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8092     Set feature = InsertComponent("P01a", "block", transform, True)
8093     Remember "0", feature
8094     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8097     doc.ClearSelection2 True
8098     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8099     Set feature = InsertComponent("P02a", "ring", transform, False)
8100     Remember "1", feature
8101     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8104     doc.ClearSelection2 True
8105     callInputs = "mate angle a={""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}} b={""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8107     doc.ClearSelection2 True
8108     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
8109     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
8110     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
8111     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
8117     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8118     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8120     doc.ClearSelection2 True
8121     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8122     Set feature = InsertComponent("P03a", "P03a", transform, True)
8123     Remember "0", feature
8124     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8125     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8127     doc.ClearSelection2 True
8128     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8129     Set feature = InsertComponent("P16a", "P16a", transform, False)
8130     Remember "1", feature
8131     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8134     doc.ClearSelection2 True
8135     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8137     doc.ClearSelection2 True
8138     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8139     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8140     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8141     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8143     doc.ClearSelection2 True
8144     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8145     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8146     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8147     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
8153     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8156     doc.ClearSelection2 True
8157     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8158     Set feature = InsertComponent("P03a", "P03a", transform, True)
8159     Remember "0", feature
8160     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8161     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8163     doc.ClearSelection2 True
8164     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8165     Set feature = InsertComponent("P16a", "P16a", transform, False)
8166     Remember "1", feature
8167     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8170     doc.ClearSelection2 True
8171     callInputs = "mate insert concentric a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8173     doc.ClearSelection2 True
8174     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8175     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8176     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8177     callInputs = "mate insert a={""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}} b={""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}"
    stepLabel = currentIdentity & ": ClearSelection2"
8179     doc.ClearSelection2 True
8180     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
8181     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
8182     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
8183     Remember "2", feature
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
8195     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8198     doc.ClearSelection2 True
8199     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8200     Set feature = InsertComponent("P01a", "P01a", transform, True)
8201     Remember "0", feature
8202     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8205     doc.ClearSelection2 True
8206     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8207     Set feature = InsertComponent("P16a", "P16a", transform, False)
8208     Remember "1", feature
8209     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""outside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8212     doc.ClearSelection2 True
8213     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8214     tangentTry = 0
8215     tangentAlign = 1
8216     tangentLog = ""
8217     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8219         doc.ClearSelection2 True
8220         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8221         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8222         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8223         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, True, tangentRadius, tangentOk)
8224         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8225         If tangentOk Then Exit Do
8226         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution outside; " & tangentLog
8227         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8229         doc.EditUndo2 1
8230         tangentAlign = 1 - tangentAlign
8231         tangentTry = tangentTry + 1
    Loop
8233     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8234     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8235     Remember "2", feature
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
8247     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8248     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8250     doc.ClearSelection2 True
8251     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8252     Set feature = InsertComponent("P01a", "P01a", transform, True)
8253     Remember "0", feature
8254     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8255     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8257     doc.ClearSelection2 True
8258     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8259     Set feature = InsertComponent("P16a", "P16a", transform, False)
8260     Remember "1", feature
8261     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""face"": {""contains"": [2.5, 0, 10], ""normal"": ""+X""}}, ""b"": {""component"": ""P01a"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""solution"": ""inside"", ""type"": ""tangent""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8264     doc.ClearSelection2 True
8265     tangentRadius = CylinderRadius(ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0))
8266     tangentTry = 0
8267     tangentAlign = 0
8268     tangentLog = ""
8269     Do
    stepLabel = currentIdentity & ": ClearSelection2"
8271         doc.ClearSelection2 True
8272         Pick ComponentCylinderGeom("P16a", 0.0025#, 0.0#, 0.01#, 1, 0, 0), False, 1
8273         Pick ComponentGeom("P01a", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
8274         Set feature = CreateMate(swMateTANGENT, tangentAlign, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0)
8275         tangentText = TangentSide(components("P16a"), 0, 0, 1, 0.0#, 0.0#, 0.01#, False, tangentRadius, tangentOk)
8276         tangentLog = tangentLog & "alignment " & CStr(tangentAlign) & ": " & tangentText & "; "
8277         If tangentOk Then Exit Do
8278         If tangentTry > 0 Then Err.Raise 5, , "Tangent mate of P16a to P01a is on the wrong side with both alignments, solution inside; " & tangentLog
8279         RecordMitigation "tangent-other-alignment", True, True
    stepLabel = currentIdentity & ": EditUndo2"
8281         doc.EditUndo2 1
8282         tangentAlign = 1 - tangentAlign
8283         tangentTry = tangentTry + 1
    Loop
8285     If tangentTry > 0 Then fallbackSuccesses("tangent-other-alignment") = fallbackSuccesses("tangent-other-alignment") + 1
8286     AppendLog currentFolder, currentIdentity, "option", 0, 0, "tangent mate side check: " & tangentLog
8287     Remember "2", feature
End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8296     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8299     doc.ClearSelection2 True
8300     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8301     Set feature = InsertComponent("P01a", "block", transform, True)
8302     Remember "0", feature
8303     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8304     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8306     doc.ClearSelection2 True
8307     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8308     Set feature = InsertComponent("P02a", "ring", transform, False)
8309     Remember "1", feature
8310     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8313     doc.ClearSelection2 True
8314     Set axis1 = WorldAxis(1, 0, 0)
8315     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8317     doc.ClearSelection2 True
8318     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8320     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8322     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8324     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8326     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8328     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8330     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8331     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
8340     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8343     doc.ClearSelection2 True
8344     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8345     Set feature = InsertComponent("P01a", "block", transform, True)
8346     Remember "0", feature
8347     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8350     doc.ClearSelection2 True
8351     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8352     Set feature = InsertComponent("P02a", "ring", transform, False)
8353     Remember "1", feature
8354     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
8355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8357     doc.ClearSelection2 True
8358     Set axis1 = WorldAxis(1, 0, 0)
8359     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
8361     doc.ClearSelection2 True
8362     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
8364     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
8366     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
8368     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8370     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8372     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
8374     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
8375     Remember "2", feature
End Sub

Private Sub Build91()
    Dim feature As Object
    Dim transform As Variant
8381     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8384     doc.ClearSelection2 True
8385     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8386     Set feature = InsertComponent("P01a", "block", transform, True)
8387     Remember "0", feature
8388     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8389     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8391     doc.ClearSelection2 True
8392     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8393     Set feature = InsertComponent("P02a", "ring", transform, False)
8394     Remember "1", feature
8395     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""master"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8396     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8398     doc.ClearSelection2 True
8399     AddConfigurationState "second", Array("ring"), "master"
8400     Set feature = lastFeature
8401     Remember "2", feature
End Sub

Private Sub Build92()
    Dim feature As Object
    Dim transform As Variant
8407     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8408     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8410     doc.ClearSelection2 True
8411     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8412     Set feature = InsertComponent("P01a", "block", transform, True)
8413     Remember "0", feature
8414     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8415     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8417     doc.ClearSelection2 True
8418     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8419     Set feature = InsertComponent("P02a", "ring", transform, False)
8420     Remember "1", feature
8421     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""configuration"", ""params"": {""active"": ""second"", ""name"": ""second"", ""suppress"": [""ring""]}, ""type"": ""app_specific""}"
8422     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8424     doc.ClearSelection2 True
8425     AddConfigurationState "second", Array("ring"), "second"
8426     Set feature = lastFeature
8427     Remember "2", feature
End Sub

Private Sub Build93()
    Dim feature As Object
    Dim transform As Variant
8433     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8434     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8436     doc.ClearSelection2 True
8437     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8438     Set feature = InsertComponent("P01a", "block", transform, True)
8439     Remember "0", feature
8440     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8443     doc.ClearSelection2 True
8444     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8445     Set feature = InsertComponent("P02a", "ring", transform, False)
8446     Remember "1", feature
8447     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""Default"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8450     doc.ClearSelection2 True
8451     AddDisplayStateState "View1", Array("ring"), "Default"
8452     Set feature = lastFeature
8453     Remember "2", feature
End Sub

Private Sub Build94()
    Dim feature As Object
    Dim transform As Variant
8459     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8462     doc.ClearSelection2 True
8463     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8464     Set feature = InsertComponent("P01a", "block", transform, True)
8465     Remember "0", feature
8466     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8469     doc.ClearSelection2 True
8470     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8471     Set feature = InsertComponent("P02a", "ring", transform, False)
8472     Remember "1", feature
8473     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""display_state"", ""params"": {""active"": ""View1"", ""hide"": [""ring""], ""name"": ""View1""}, ""type"": ""app_specific""}"
8474     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8476     doc.ClearSelection2 True
8477     AddDisplayStateState "View1", Array("ring"), "View1"
8478     Set feature = lastFeature
8479     Remember "2", feature
End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
8486     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8487     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8489     doc.ClearSelection2 True
8490     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8491     Set feature = InsertComponent("P01a", "block", transform, True)
8492     Remember "0", feature
8493     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8496     doc.ClearSelection2 True
8497     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8498     Set feature = InsertComponent("P02a", "ring", transform, False)
8499     Remember "1", feature
8500     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
8501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8503     doc.ClearSelection2 True
8504     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8506     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8508     doc.GraphicsRedraw2
8509     Set feature = lastFeature
8510     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
8517     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8518     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8520     doc.ClearSelection2 True
8521     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
8522     Set feature = InsertComponent("P01a", "block", transform, True)
8523     Remember "0", feature
8524     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
8525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8527     doc.ClearSelection2 True
8528     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
8529     Set feature = InsertComponent("P02a", "ring", transform, False)
8530     Remember "1", feature
8531     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
8532     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8534     doc.ClearSelection2 True
8535     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
8537     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
8539     doc.GraphicsRedraw2
8540     Set feature = lastFeature
8541     Remember "2", feature
End Sub

Private Sub Build97()

End Sub

Private Sub Build98()

End Sub

Private Sub Build99()

End Sub

Private Sub Build100()

End Sub

Private Sub Build101()

End Sub

Private Sub Build102()

End Sub

Private Sub Build103()

End Sub

Private Sub Build104()

End Sub

Private Sub Build105()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
8582     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
8583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8585     doc.ClearSelection2 True
8586     StartSketch "XZ", Nothing, 0.0#
8587     p = LocalPoint(0.0#, 0.0#, 0.0#)
8588     q = LocalPoint(0.04#, 0.0#, 0.0#)
8589     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8590     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8592     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8593     EndEntity
8594     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8596     segment.ConstructionGeometry = False
8597     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8598     p = LocalPoint(0.04#, 0.0#, 0.0#)
8599     q = LocalPoint(0.04#, 0.0#, 0.005#)
8600     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8601     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8603     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8604     EndEntity
8605     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8607     segment.ConstructionGeometry = False
8608     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8609     p = LocalPoint(0.04#, 0.0#, 0.005#)
8610     q = LocalPoint(0.005#, 0.0#, 0.005#)
8611     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8612     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8614     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8615     EndEntity
8616     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8618     segment.ConstructionGeometry = False
8619     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8620     p = LocalPoint(0.005#, 0.0#, 0.005#)
8621     q = LocalPoint(0.005#, 0.0#, 0.03#)
8622     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8623     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8625     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8626     EndEntity
8627     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8629     segment.ConstructionGeometry = False
8630     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8631     p = LocalPoint(0.005#, 0.0#, 0.03#)
8632     q = LocalPoint(0.0#, 0.0#, 0.03#)
8633     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8634     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8636     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8637     EndEntity
8638     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8640     segment.ConstructionGeometry = False
8641     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
8642     p = LocalPoint(0.0#, 0.0#, 0.03#)
8643     q = LocalPoint(0.0#, 0.0#, 0.0#)
8644     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
8645     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
8647     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
8648     EndEntity
8649     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
8651     segment.ConstructionGeometry = False
8652     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
8654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
8656     doc.SketchManager.InsertSketch True
8657     Set feature = NewestFeature()
8658     Remember "0", feature
8659     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
8660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8662     doc.ClearSelection2 True
8663     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
8665     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
8667     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
8668     Remember "1", feature
8669     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
8670     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8672     doc.ClearSelection2 True
8673     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
8674     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
8676     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
8677     Remember "2", feature
End Sub

Private Sub Build106()
    Dim feature As Object
8682     apiInputs = "op=0 inputs(mm)={""dimensions"": [{""between"": [[0, 0, 0], [40, 0, 0]], ""type"": ""linear"", ""value"": 40}, {""between"": [[0, 0, 0], [0, 0, 30]], ""type"": ""linear"", ""value"": 30}, {""between"": [[40, 0, 0], [40, 0, 5]], ""type"": ""linear"", ""value"": 5}, {""between"": [[0, 15, 5], [25, 15, 5]], ""type"": ""linear"", ""value"": 25}], ""dims"": true, ""export"": {""format"": ""DXF"", ""scale"": ""1:1"", ""text"": ""not_exploded"", ""version"": [2018, 2000]}, ""kind"": ""drawing"", ""model"": ""D04a"", ""template"": ""default_metric"", ""title_block"": ""default"", ""type"": ""drawing"", ""views"": [{""orientation"": ""show_L"", ""scale"": ""1:1"", ""type"": ""base""}, {""direction"": ""vertical"", ""type"": ""projected""}, {""direction"": ""beside"", ""type"": ""projected""}]}"
8683     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
8685     doc.ClearSelection2 True
8686     BuildDrawing "D04a", Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.03#, 0.03#), Array(Array(40.0#, Array(0.0#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.0#)), Array(30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 0.03#)), Array(5.0#, Array(0.04#, 0.0#, 0.0#), Array(0.04#, 0.0#, 0.005#)), Array(25.0#, Array(0.0#, 0.015#, 0.005#), Array(0.025#, 0.015#, 0.005#))), Array(0.08#, 0.15#, 0.08#, 0.09#, 0.16#, 0.15#, 0.012#)
8687     Set feature = doc
8688     Remember "0", feature
End Sub
