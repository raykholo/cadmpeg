Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.22.2 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.22.2"
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Documents\\FixtureBuilder (created if missing). No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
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
Private app As Object
Private doc As Object
Private refs As Object
Private lastFeature As Object
Private root As String
Private currentFolder As String
Private components As Object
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

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long
    Dim oldStep As Long, fs As Object, shellApp As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
91     On Error GoTo Fatal
92     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
94     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
96     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
97     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
99     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
101     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
102     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
104     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
106     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
107     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
109     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
111     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
112     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
114     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
116     revision = app.RevisionNumber()
117     pieces = Split(revision, ".")
118     swMajor = CLng(pieces(0))
119     version = CStr(CLng(pieces(0)) + 1992)
120     build = "0"
121     If UBound(pieces) > 0 Then
122         build = pieces(1)
123         For i = 2 To UBound(pieces)
124             build = build & "-" & pieces(i)
        Next i
    End If
127     target = OUTPUT_FOLDER
128     Set fs = CreateObject("Scripting.FileSystemObject")
129     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
132         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
134         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
136     root = "SolidWorks-" & version & "-" & build
    stepLabel = currentIdentity & ": BuildPath"
138     folder = fs.BuildPath(target, root)
    ' Refuse reuse so failed partials or previous-run files cannot enter the zip.
    stepLabel = currentIdentity & ": FolderExists"
141     If fs.FolderExists(folder) Then Err.Raise 5, , "Output folder already exists"
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
143     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
145     oldStep = app.GetUserPreferenceIntegerValue(78)
146     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
148     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
149     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
151     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
152     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision
153     For i = 0 To 99 - 1
154         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
156     Set shellApp = CreateObject("WScript.Shell")
157     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
161     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
162     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
163     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
166     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
167     On Error Resume Next
168     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
169     Resume Cleanup
Cleanup:
171     On Error Resume Next
172     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
174     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
175     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
176     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
178     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
179     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
180     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
182     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
183     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
184     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
186     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
187     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
188     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
190     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
191     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
192     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
202     On Error GoTo Failed
203     Set doc = Nothing
204     Set loadedDocs = Nothing
205     started = Timer
206     identity = DesignId(index)
207     currentIdentity = identity
208     Set mitigations = CreateObject("Scripting.Dictionary")
209     Set primaryFailures = CreateObject("Scripting.Dictionary")
210     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
211     matrixLogged = False
212     drivenCount = 0
213     Set widthDimension = Nothing
214     apiInputs = "": callInputs = ""
215     stepLabel = identity & ": preflight"
216     status = "failed"
217     files = "[]"
218     currentFolder = folder
219     message = Unsupported(index)
220     If Len(message) = 0 Then message = MissingDependency(index, folder)
221     If Len(message) = 0 Then message = VersionGate(index, major)
222     If major < 26 Then message = "needs SolidWorks 2018+"
223     If Len(message) > 0 Then
224         status = "not_scripted"
225         GoTo Finished
    End If
227     Set refs = CreateObject("Scripting.Dictionary")
228     Set components = CreateObject("Scripting.Dictionary")
229     Set loadedDocs = New Collection
230     Set lastFeature = Nothing
231     template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    stepLabel = currentIdentity & ": NewDocument"
233     Set doc = app.NewDocument(template, 0, 0#, 0#)
234     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
236     oldFeatureErrors = doc.ShowFeatureErrorDialog
237     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
239     doc.ShowFeatureErrorDialog = False
240     BuildDesign index
    stepLabel = currentIdentity & ": EditRebuild3"
242     If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
243     VerifyEquations
244     If Not IsAssembly(index) Then VerifyDesign index
245     Set fs = CreateObject("Scripting.FileSystemObject")
246     native = identity & IIf(IsAssembly(index), ".sldasm", ".sldprt")
247     stepFile = identity & ".step"
248     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
250     SaveFile fs.BuildPath(folder, native)
251     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
253     SaveFile fs.BuildPath(folder, stepFile)
254     status = "ok"
255     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
256     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
259     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
260     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
261     status = "failed"
262     files = "[]"
263     Resume Finished
Finished:
265     On Error GoTo ReportFailed
266     priorRows = resultRows
267     If Len(priorRows) > 0 Then priorRows = priorRows & ","
268     GoSub PersistRow
269     On Error GoTo CleanupFailed
270     EndEntity
271     If status <> "ok" Then
272         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
274         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
276         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
278         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
280     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
282         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
284         app.CloseDoc doc.GetTitle()
    End If
286     Set doc = Nothing
287     If Not loadedDocs Is Nothing Then
288         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
290             app.CloseDoc CStr(title)
        Next title
    End If
293     Set loadedDocs = Nothing
294     On Error GoTo ReportFailed
295     GoSub PersistRow
296     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
297     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
300     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
301     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
302     status = "failed"
303     files = "[]"
304     GoSub PersistRow
305     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
308     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
310     elapsed = Timer - started
311     If elapsed < 0 Then elapsed = elapsed + 86400#
312     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
316     resultRows = priorRows & resultRow
317     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
318     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
324     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
325     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
330     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
332     TryTopologySelect = topology.Select4(appendSelection, data)
333     Exit Function
Failed:
335     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
340     If swMajor < 34 And Not always Then Exit Sub
341     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
342     mitigations(itemName) = mitigations(itemName) + 1
343     If primaryFailed Then
344         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
345         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
346         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
352     For Each itemName In mitigations.Keys
353         If Len(entries) > 0 Then entries = entries & " "
354         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
355         If primaryFailures.Exists(itemName) Then
356             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
359     If Len(entries) = 0 Then entries = "none"
360     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
365     For Each itemName In mitigations.Keys
366         If Len(entries) > 0 Then entries = entries & ","
367         counts = "{""count"":" & CStr(mitigations(itemName))
368         If primaryFailures.Exists(itemName) Then
369             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
371         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
373     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
378     channel = FreeFile
379     Open folder & "\FixtureBuilder.log" For Append As #channel
380     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
383     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
388     Set fs = CreateObject("Scripting.FileSystemObject")
389     If Len(tried) > 0 Then tried = tried & "; "
390     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
392     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
399     Set fs = CreateObject("Scripting.FileSystemObject")
400     Select Case kind
        Case "part"
402             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
404             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
406             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
408     If Len(override) > 0 Then
409         candidate = TryTemplate(override, tried)
410         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
413     defaultTemplate = app.GetUserPreferenceStringValue(preference)
414     If Len(defaultTemplate) > 0 Then
415         candidate = TryTemplate(defaultTemplate, tried)
416         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
419     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
421     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
423     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
425     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
427     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
429     extension = fs.GetExtensionName(filename)
430     For Each folder In Split(folders, ";")
431         folder = Trim$(CStr(folder))
432         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
434             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
435             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
437             match = fs.BuildPath(folder, "*." & extension)
438             If Len(tried) > 0 Then tried = tried & "; "
439             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
441             If fs.FolderExists(folder) Then
442                 match = Dir$(match)
443                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
445                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
446                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
447                     match = Dir$()
                Loop
            End If
        End If
    Next folder
452     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
456     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
462     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
463     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
469     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
471     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
473     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
475     Set manager = doc.Extension.CustomPropertyManager("")
476     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
478         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
480         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
483     configs = doc.GetConfigurationNames()
484     If Not IsEmpty(configs) Then
485         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
487             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
488             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
490                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
492                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
500     text = Replace(text, "\", "\\")
501     text = Replace(text, Chr$(34), "\" & Chr$(34))
502     text = Replace(text, vbCr, "\r")
503     text = Replace(text, vbLf, "\n")
504     text = Replace(text, vbTab, "\t")
505     For code = 0 To 31
506         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
508     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
513     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
514     Set regex = CreateObject("VBScript.RegExp")
515     regex.Global = True
516     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
517     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
522     Set stream = CreateObject("ADODB.Stream")
523     stream.Type = 2
524     stream.Charset = "utf-8"
525     stream.Open
526     stream.WriteText text
527     stream.Position = 0
528     stream.Type = 1
529     stream.Position = 3
530     Set binaryStream = CreateObject("ADODB.Stream")
531     binaryStream.Type = 1
532     binaryStream.Open
533     stream.CopyTo binaryStream
534     binaryStream.SaveToFile path, 2
535     binaryStream.Close
536     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
540     If itemName = "last" Then
541         Set Ref = lastFeature
    Else
543         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
548     Require feature, "Feature API returned no feature"
549     Set lastFeature = feature
550     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
552     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
556     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
560     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
566     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
568     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
570     data.Mark = mark
    stepLabel = currentIdentity & ": SketchSegment"
572     If TypeOf entity Is SldWorks.SketchSegment Then
573         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
575         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
577         Set topology = entity
578         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
582             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
583             selected = TryTopologySelect(topology, appendSelection, data)
584             afterSelect = before
585             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
587                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
588                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
589                 If Select4Grew(appendSelection, before, afterSelect) Then
590                     RecordMitigation "select4-false-but-selected", True
591                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
592                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
597             selected = topology.Select4(appendSelection, data)
        End If
599         If Not selected Then
600             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
601             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
603             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
604                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
606             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
614     If appendSelection Then
615         Select4Grew = (after = before + 1)
    Else
617         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
626     If Not appendSelection Then Exit Function
627     RecordMitigation "multiselect2-append-count", True
628     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
629     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
630     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
631     If after <> before + 1 Then Exit Function
632     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
633     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
639     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
640     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
641     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
642     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
649     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
651     bodies = PartDocument(doc).GetBodies2(0, False)
652     If Not IsEmpty(bodies) Then
653         For Each body In bodies
654             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
656                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
659                 entities = body.GetEdges()
            End If
661             If Not IsEmpty(entities) Then
662                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
664                     closeFlag = entity.GetClosestPointOn(x, y, z)
665                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
666                     matches = False
667                     If distance <= 0.0000001 ^ 2 Then
668                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
670                             normal = entity.Normal
671                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
674                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
676                             tangent = curve.Evaluate2(closeFlag(3), 1)
677                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
678                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
681                     If matches Then
682                         count = count + 1
683                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
689     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
695     doc.ClearSelection2 True
696     If Not face Is Nothing Then
697         sketchPlane = "face"
698         Pick face, False, 0
    Else
700         sketchPlane = plane
701         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
703         Set feature = doc.FirstFeature()
704         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
706             If feature.GetTypeName2() = "RefPlane" Then
707                 If count = wanted Then Exit Do
708                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
711             Set feature = feature.GetNextFeature()
        Loop
713         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
715         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
716         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
718             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
719             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
721             doc.ClearSelection2 True
722             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
724             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
728     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
730     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
735     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
737     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
738     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
739     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
741     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
743     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
744     Require active, "Assembly activation failed"
745     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
747     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
748     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
750     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
751     Set components(itemName) = component
752     Ground component, grounded
753     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
758     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
760     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
761     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
763         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
766         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
772     Set assemblyDoc = doc
773     On Error GoTo Failed
774     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
776     Set doc = component.GetModelDoc2()
777     Require doc, "Component model is not loaded"
778     Set entity = Geom(kind, x, y, z, nx, ny, nz)
779     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
781     Set ComponentGeom = component.GetCorrespondingEntity(entity)
782     Require ComponentGeom, "Component entity mapping failed"
783     Exit Function
Failed:
785     message = "(line " & CStr(Erl) & "): " & Err.Description
786     Set doc = assemblyDoc
787     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long
    stepLabel = currentIdentity & ": AddMate5"
793     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
    ' swAddMateError_e: swAddMateError_NoError = 1 is success (0 is ErrorUnknown); round 4 failed every mate on 1.
795     If errors <> swAddMateError_NoError Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors)
796     Require CreateMate, "Mate API returned no mate"
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
801     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
803     Set feature = doc.FirstFeature()
804     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
806         If feature.GetTypeName2() = "RefPlane" Then
807             If count = wanted Then Exit Do
808             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
811         Set feature = feature.GetNextFeature()
    Loop
813     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
815     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
817     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
818     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
820         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
821         Require feature, "Reference plane failed"
822         Set feature = NewestFeature()
    End If
824     Require feature, "Reference plane failed"
825     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
831     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
833     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
835     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
836     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
838     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
840     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
842     doc.ClearSelection2 True
843     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
845     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
846     Set WorldAxis = NewestFeature()
847     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
853     Set vertex = edge.GetStartVertex()
854     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
856     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
858     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
859     For i = 0 To 1
860         Set vertex = vertices(i)
861         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
863         point = vertex.GetPoint()
864         If PointDistance(point, startPoint) <= 0.0000001 Then
865             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
867             radii(i) = endRadius
        Else
869             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
872     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
873     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
877     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
883     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
884     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
886     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
891     ReDim result(LBound(values) To UBound(values))
892     For i = LBound(values) To UBound(values)
893         result(i) = CDbl(values(i))
    Next i
895     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
900     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
902     Set point = app.GetMathUtility().CreatePoint(coordinates)
903     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
905     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
907     Set point = point.MultiplyTransform(sketchTransform)
908     Require point, "Math point transform failed"
909     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
912         values = point.ArrayData
913         RecordMitigation "arraydata-copy-always"
914         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
915             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
917             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
921         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
932     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
933     matrix = TransformValues(sketchTransform)
934     If Not MatrixUsable(matrix) Then Exit Function
935     localValues = MatrixPoint(matrix, x, y, z)
936     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
937     RecordMitigation "localpoint-arraydata-mismatch"
938     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
941     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
950     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
951     If planar Then
952         mapped = PlaneMap(x, y, z)
953         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
954             RecoverLocalPoint = mapped
955             Exit Function
        End If
    End If
958     RecordMitigation "localpoint-zero-detected"
959     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
960     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
961     If Not matrixLogged Then
962         If IsArray(matrix) Then
963             note = note & " matrix=" & NumberList(matrix)
        Else
965             note = note & " matrix=unavailable"
        End If
967         matrixLogged = True
    End If
969     If MatrixUsable(matrix) Then
970         localValues = MatrixPoint(matrix, x, y, z)
971         If planar Then
972             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
973                 RecordMitigation "localpoint-matrix-mismatch"
974                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
975                 localValues = Empty
            End If
        End If
978         If IsArray(localValues) Then
979             RecordMitigation "localpoint-matrix"
980             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
981             RecoverLocalPoint = localValues
982             Exit Function
        End If
    End If
985     If planar Then
986         RecordMitigation "localpoint-planemap"
987         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
988         RecoverLocalPoint = mapped
989         Exit Function
    End If
991     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
992     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
998     On Error GoTo Failed
999     TransformValues = sketchTransform.ArrayData
1000     Exit Function
Failed:
1002     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
1008     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1018     If Not IsArray(matrix) Then Exit Function
1019     first = LBound(matrix)
1020     If UBound(matrix) - first < 12 Then Exit Function
1021     For i = 0 To 12
1022         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1024     For i = 0 To 2
1025         For j = 0 To 2
1026             dot = 0#
1027             For k = 0 To 2
1028                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1030             expected = 0#
1031             If i = j Then expected = 1#
1032             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1035     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1041     first = LBound(matrix)
1042     scaleFactor = CDbl(matrix(first + 12))
1043     For j = 0 To 2
1044         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1046     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1051     For i = LBound(values) To UBound(values)
1052         If i > LBound(values) Then text = text & ","
1053         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1055     NumberList = text
End Function

Private Sub BeginEntity()
1059     If swMajor < 34 Then Exit Sub
1060     oldAddToDB = doc.SketchManager.AddToDB
1061     entityModeSaved = True
1062     doc.SketchManager.AddToDB = True
1063     RecordMitigation "addtodb-always"
1064     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1068     If Not entityModeSaved Then Exit Sub
1069     doc.SketchManager.AddToDB = oldAddToDB
1070     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1076     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1078     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1080     Set display = doc.AddDimension2(x, y, z)
1081     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1083     Set value = display.GetDimension2(0)
1084     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1086     value.SystemValue = size
1087     Set lastDimension = value
End Sub

Private Sub AddEquation(ByVal text As String)
    ' IEquationMgr.Add2(Index, Equation, Solve) -> index, -1 on failure.
    Dim equations As Object, index As Long
    stepLabel = currentIdentity & ": GetEquationMgr"
1094     Set equations = doc.GetEquationMgr()
1095     Require equations, "GetEquationMgr returned nothing"
    stepLabel = currentIdentity & ": Add2"
1097     index = equations.Add2(equations.GetCount(), text, True)
1098     If index < 0 Then Err.Raise 5, , "IEquationMgr.Add2 rejected the equation " & text
End Sub

Private Sub DriveDimension(ByVal target As Object, ByVal rightSide As String, ByVal expected As Double, ByVal label As String)
    ' Link a dimension to a global-variable expression; VerifyEquations checks it after the rebuild.
    Dim text As String
1104     Require target, "Nothing to drive for " & label
    stepLabel = currentIdentity & ": FullName"
1106     text = """" & target.FullName & """ = " & rightSide
1107     AddEquation text
1108     If drivenCount > 15 Then Err.Raise 5, , "Too many driven dimensions"
1109     Set drivenDimensions(drivenCount) = target
1110     drivenExpected(drivenCount) = expected
1111     drivenLabels(drivenCount) = label & ": " & text
1112     drivenCount = drivenCount + 1
End Sub

Private Sub VerifyEquations()
    Dim i As Long, measured As Double
1117     For i = 0 To drivenCount - 1
    stepLabel = currentIdentity & ": SystemValue"
1119         measured = drivenDimensions(i).SystemValue
1120         If Abs(measured - drivenExpected(i)) > 0.000000001 Then Err.Raise 5, , "Equation did not drive its dimension: " & drivenLabels(i) & "; dimension is " & NumberList(Array(measured)) & " m, expected " & NumberList(Array(drivenExpected(i))) & " m"
    Next i
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1128     Set feature = doc.FeatureByPositionReverse(0)
1129     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1131         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1133     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1139     Set feature = doc.FirstFeature()
1140     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1142         If feature.GetTypeName2() = wanted Then
1143             Set FindFeature = feature
1144             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1147         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1153     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1154     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1160     bodies = SolidBodies()
1161     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1163         properties = body.GetMassProperties(1#)
1164         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1166     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1173     direction(axisIndex) = side
1174     bodies = SolidBodies()
1175     first = True
1176     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1178         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1179         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1184         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1185         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1191     measured = MeasuredVolume()
1192     tolerance = 0.0001 * Abs(expected)
1193     If tolerance < 0.05 Then tolerance = 0.05
1194     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1195     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1200     measured = MeasuredExtreme(axisIndex, side)
1201     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1202     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1203     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1208     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1209     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1210     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1215     Set feature = FindFeature("SheetMetal")
1216     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1218     Set sheetData = feature.GetDefinition()
1219     Require sheetData, "Sheet-Metal feature data unavailable"
1220     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1225             Set allowance = sheetData.GetCustomBendAllowance()
1226             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1228             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1230             measured = allowance.KFactor
    End Select
1232     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1233     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1237     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1238     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function PrepareBaseFlange(ByVal profileFeature As Object, ByVal kFactor As Double, ByVal withAllowance As Boolean) As Object
    ' Fresh K-factor allowance (or Nothing) and the profile sketch selected at mark 0.
    Dim allowance As Object
1244     If withAllowance Then
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1246         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1247         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1249         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1251         allowance.KFactor = kFactor
    End If
    stepLabel = currentIdentity & ": ClearSelection2"
1254     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1256     If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profile selection failed"
1257     Set PrepareBaseFlange = allowance
End Function

Private Function BaseFlangeFeature(ByVal profileFeature As Object, ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal reverseSide As Boolean) As Object
    ' Round 5. InsertSheetMetalBaseFlange2 returned no feature for every sheet-metal
    ' recipe on revision 34.4.0 (round 4). Three attempts, each failure kept: the
    ' corrected call, the API Help example's argument shape, then the
    ' IBaseFlangeFeatureData route (CreateDefinition(swFmBaseFlange)).
    Dim allowance As Object, feature As Object, failures As String, baseInputs As String
    Dim sheet As Object, sheetData As Object, baseData As Object, modified As Boolean
1267     baseInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
1268     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1269     callInputs = baseInputs & " first call: EndCondition1=Blind DirToUse=1 UseDefaultRelief=True UseFeatScope=False UseAutoSelect=False"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1271     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 1, allowance, True, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, False, False)
1272     If Not feature Is Nothing Then
1273         Set BaseFlangeFeature = feature
1274         Exit Function
    End If
1276     failures = "InsertSheetMetalBaseFlange2 (corrected call) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 2: the API Help "Create Sheet Metal Base Flange" example's shape
    ' (default bend allowance, default relief, ratio 0.5, DirToUse 0). The Help
    ' pages were script-rendered and not retrievable; this shape is reconstructed.
1280     RecordMitigation "baseflange-doc-example", True, True
1281     PrepareBaseFlange profileFeature, kFactor, False
1282     callInputs = baseInputs & " doc-example shape: PCBA=Nothing DirToUse=0 UseDefaultRelief=True"
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1284     Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0#, False, swEndCondBlind, swEndCondBlind, 0, Nothing, True, swSheetMetalReliefRectangular, 0#, 0#, 0.5, False, True, False, False)
1285     If Not feature Is Nothing Then
1286         fallbackSuccesses("baseflange-doc-example") = fallbackSuccesses("baseflange-doc-example") + 1
        ' No allowance object was passed: set the K-factor on the Sheet-Metal feature.
1288         Set sheet = FindFeature("SheetMetal")
1289         Require sheet, "No Sheet-Metal feature after the doc-example base flange"
    stepLabel = currentIdentity & ": GetDefinition"
1291         Set sheetData = sheet.GetDefinition()
1292         Require sheetData, "Sheet-Metal feature data unavailable"
    stepLabel = currentIdentity & ": AccessSelections"
1294         If Not sheetData.AccessSelections(doc, Nothing) Then Err.Raise 5, , "ISheetMetalFeatureData.AccessSelections failed"
    stepLabel = currentIdentity & ": BendAllowanceType"
1296         sheetData.BendAllowanceType = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1298         sheetData.KFactor = kFactor
    stepLabel = currentIdentity & ": ModifyDefinition"
1300         modified = sheet.ModifyDefinition(sheetData, doc, Nothing)
    stepLabel = currentIdentity & ": ReleaseSelectionAccess"
1302         sheetData.ReleaseSelectionAccess
1303         If Not modified Then Err.Raise 5, , "ModifyDefinition could not set the K-factor on the doc-example base flange: " & callInputs
1304         Set BaseFlangeFeature = feature
1305         Exit Function
    End If
1307     failures = failures & "; InsertSheetMetalBaseFlange2 (doc-example shape) returned no feature: " & callInputs & SelectionSummary()
    ' Attempt 3: the feature-data route InsertSheetMetalBaseFlange2 is superseded by.
1309     RecordMitigation "baseflange-featuredata", True, True
1310     Set allowance = PrepareBaseFlange(profileFeature, kFactor, True)
1311     callInputs = baseInputs & " feature data: Initialize(UseMaterial=False, OverrideAllowance=True, relief Rectangular ratio 0.5) UseGaugeTable=False"
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1313     Set baseData = doc.FeatureManager.CreateDefinition(swFmBaseFlange)
1314     If baseData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmBaseFlange) returned nothing; " & failures
    stepLabel = currentIdentity & ": Initialize"
1316     baseData.Initialize False, True, allowance, False, swSheetMetalReliefRectangular, True, 0.5, 0#, 0#
    stepLabel = currentIdentity & ": Thickness"
1318     baseData.Thickness = thickness
    stepLabel = currentIdentity & ": ReverseThickness"
1320     baseData.ReverseThickness = reverseSide
    stepLabel = currentIdentity & ": BendRadius"
1322     baseData.BendRadius = radius
    stepLabel = currentIdentity & ": UseGaugeTable"
1324     baseData.UseGaugeTable = False
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1326     Set feature = doc.FeatureManager.CreateFeature(baseData)
1327     If Not feature Is Nothing Then
1328         fallbackSuccesses("baseflange-featuredata") = fallbackSuccesses("baseflange-featuredata") + 1
1329         Set BaseFlangeFeature = feature
1330         Exit Function
    End If
1332     failures = failures & "; CreateFeature(IBaseFlangeFeatureData) returned no feature: " & callInputs & SelectionSummary()
1333     Err.Raise 5, , "Base flange failed three ways: " & failures
End Function

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the
    ' requested side of the sketch plane; ThickenDir's sense is not documented,
    ' so a wrong side is undone once and rebuilt with ThickenDir reversed.
    Dim profileFeature As Object, feature As Object, attempt As Long
    Dim reverseSide As Boolean, near As Double, far As Double, origin As Double, depth As Double, wrong As Boolean
1342     Set profileFeature = lastFeature
1343     Require profileFeature, "Base flange profileFeature sketch missing"
1344     origin = planeOffset * 1000#
1345     depth = thickness * 1000#
1346     For attempt = 0 To 1
1347         Set feature = BaseFlangeFeature(profileFeature, thickness, radius, kFactor, reverseSide)
1348         near = MeasuredExtreme(axisIndex, -side)
1349         far = MeasuredExtreme(axisIndex, side)
1350         If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then Exit For
1351         wrong = Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001
1352         If attempt = 1 Or Not wrong Then Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
1353         RecordMitigation "baseflange-thicken-reverse", True, True
    stepLabel = currentIdentity & ": EditUndo2"
1355         doc.EditUndo2 1
1356         If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
1357         reverseSide = True
    Next attempt
1359     If reverseSide Then fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
1360     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
1361     Set BaseFlange = feature
End Function

Private Function FlangeProfile(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
1370     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
1372     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
1373     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
1375     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1377     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
1379     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1381     Set profileSketch = doc.SketchManager.ActiveSketch
1382     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1384     matrix = TransformValues(profileSketch.ModelToSketchTransform)
1385     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
1386     If IsArray(spanStart) Then
1387         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
1388         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
1389         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
1393         doc.ClearSelection2 True
1394         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
1396         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
1398         segments = profileSketch.GetSketchSegments()
1399         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
1400         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
1402         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
1404         Set endPoint = profileLine.GetEndPoint2()
1405         Require startPoint, "Converted flange edge has no start point"
1406         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
1408         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
1410         pb = Array(endPoint.X, endPoint.Y, 0#)
1411         count = 4
    End If
1413     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
1414     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
1415     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
1416     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
1417     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
1418     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
1419     For i = 0 To count - 2
1420         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
1421         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1423         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
1424         EndEntity
1425         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
1428     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1430     doc.SketchManager.InsertSketch True
1431     Set FlangeProfile = profileSketch
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
1435     Set flangeEdges(0) = edge
1436     Set flangeSketches(0) = FlangeProfile(edge, angle, height, axisIndex, side, spanStart, spanEnd)
1437     Set EdgeFlange = FlangeFeature(1, angle, height, dimType, positionType, radius, reliefMode, reliefType, reliefWidth, reliefDepth, -1#)
End Function

Private Function FlangeFeature(ByVal count As Long, ByVal angle As Double, ByVal height As Double, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double, ByVal cornerGap As Double) As Object
    ' count edges in flangeEdges/flangeSketches (typed Object arrays: the API wants
    ' dispatch arrays). cornerGap >= 0 sets IEdgeFlangeFeatureData.GapDistance (several edges).
    Dim edges() As Object, sketches() As Object, edgeList As Variant, sketchList As Variant, i As Long
    Dim result As Long, feature As Object, flangeData As Object
1445     ReDim edges(count - 1)
1446     ReDim sketches(count - 1)
1447     For i = 0 To count - 1
1448         Set edges(i) = flangeEdges(i)
1449         Set sketches(i) = flangeSketches(i)
    Next i
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1452     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
1453     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
1454     edgeList = edges
1455     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
1457     result = flangeData.AddEdges(edgeList, sketchList)
1458     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
1460     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
1462     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
1464     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
1466     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
1468     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
1470     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
1472     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
1474     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
1476     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
1478     flangeData.UseDefaultBendRelief = (reliefMode = 0)
1479     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
1481         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
1483         flangeData.UseReliefRatio = (reliefMode = 1)
1484         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
1486             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
1489             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
1491             flangeData.ReliefDepth = reliefDepth
        End If
    End If
    stepLabel = currentIdentity & ": GapDistance"
1495     If cornerGap >= 0# Then flangeData.GapDistance = cornerGap
1496     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth)) & " edges=" & CStr(count) & IIf(cornerGap >= 0#, " GapDistance(m)=" & NumberList(Array(cornerGap)), "")
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1498     Set feature = doc.FeatureManager.CreateFeature(flangeData)
1499     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
1501     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
1502     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
1503         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
1505     Set EdgeFlange = feature
End Function

Private Function CornerReliefFeature(ByVal reliefType As Long, ByVal sizeValue As Double, ByVal reliefName As String, ByVal gapValue As Double) As Object
    ' Two-bend Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) on
    ' the corners the multi-edge flange created. The type is mapped exactly; the size
    ' goes to ISMCornerReliefData.SlotLength/SlotWidth (their meaning per relief type
    ' is undocumented) and is read back so a size that did not stick fails.
    Dim cornerData As Object, corners As Variant, holder As Variant, cornerItem As Object, reliefError As Long, index As Long
1514     callInputs = "Initialize(TwoBend) CollectAllCorners(ReliefType=" & CStr(reliefType) & ") size(m)=" & NumberList(Array(sizeValue)) & " relief=" & reliefName
    stepLabel = currentIdentity & ": ClearSelection2"
1516     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1518     Set cornerData = doc.FeatureManager.CreateDefinition(swFmCornerRelief)
1519     If cornerData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmCornerRelief) returned nothing"
    stepLabel = currentIdentity & ": Initialize"
1521     If Not cornerData.Initialize(swCornerReliefBendType_TwoBend) Then Err.Raise 5, , "ICornerReliefFeatureData.Initialize(TwoBend) returned False: " & callInputs
    stepLabel = currentIdentity & ": CollectAllCorners"
1523     reliefError = cornerData.CollectAllCorners(reliefType, corners)
1524     If reliefError <> 0 Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
1525     If Not IsArray(corners) Then Err.Raise 5, , "ICornerReliefFeatureData.CollectAllCorners found no corners after the multi-edge flange: " & callInputs
1526     For index = LBound(corners) To UBound(corners)
1527         Set cornerItem = corners(index)
1528         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": RatioToThickness"
1530             cornerItem.RatioToThickness = False
    stepLabel = currentIdentity & ": SlotLength"
1532             cornerItem.SlotLength = sizeValue
    stepLabel = currentIdentity & ": SlotWidth"
1534             cornerItem.SlotWidth = sizeValue
        End If
    Next index
1537     For index = 0 To UBound(corners) - LBound(corners)
    stepLabel = currentIdentity & ": GetCornerAtIndex"
1539         reliefError = cornerData.GetCornerAtIndex(index, holder)
1540         If reliefError <> 0 Then Err.Raise 5, , "GetCornerAtIndex(" & CStr(index) & ") returned swCornerReliefError_e " & CStr(reliefError) & ": " & callInputs
1541         Set cornerItem = holder
1542         If reliefType <> swCornerTearRelief Then
    stepLabel = currentIdentity & ": SlotLength"
1544             If Abs(cornerItem.SlotLength - sizeValue) > 0.000000001 Or Abs(cornerItem.SlotWidth - sizeValue) > 0.000000001 Then Err.Raise 5, , "Corner " & CStr(index) & " kept SlotLength=" & NumberList(Array(cornerItem.SlotLength)) & " SlotWidth=" & NumberList(Array(cornerItem.SlotWidth)) & ", not the requested " & NumberList(Array(sizeValue)) & " m: " & callInputs
        End If
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1548     Set CornerReliefFeature = doc.FeatureManager.CreateFeature(cornerData)
1549     If CornerReliefFeature Is Nothing Then Err.Raise 5, , "CreateFeature(corner relief) returned no feature: " & callInputs
1550     AppendLog currentFolder, currentIdentity, "option", 0, 0, "corner relief " & reliefName & ": type mapped to swCornerReliefType_e " & CStr(reliefType) & "; corner_relief_size set as SlotLength and SlotWidth of each corner (" & IIf(reliefType = swCornerTearRelief, "tear relief has no size", "unverified meaning per relief type") & "); corner_gap set as IEdgeFlangeFeatureData.GapDistance"
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
1560     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
1562     b = edge.GetEndVertex().GetPoint()
1563     length = PointDistance(a, b)
1564     If kind = "width" Then
1565         If PointDistance(corner, b) < 0.000000001 Then
1566             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
1568             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
1570         startAt = firstValue: endAt = firstValue + secondValue
    Else
1572         k = 0
1573         For i = 1 To 2
1574             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
1576         If b(k) < a(k) Then
1577             swap = a: a = b: b = swap
        End If
1579         startAt = firstValue: endAt = length - secondValue
    End If
1581     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
1582     For i = 0 To 2
1583         unit(i) = (b(i) - a(i)) / length
1584         startPoint(i) = a(i) + unit(i) * startAt
1585         endPoint(i) = a(i) + unit(i) * endAt
    Next i
1587     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
1594     first = LBound(matrix)
1595     du = pb(0) - pa(0): dv = pb(1) - pa(1)
1596     length = Sqr(du * du + dv * dv)
1597     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
1598     nu = -dv / length: nv = du / length
1599     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
1600     If component * side < 0 Then
1601         nu = -nu: nv = -nv: component = -component
    End If
1603     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
1604     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long) As Object
    ' Point and lengths in metres. A hem folded away from the requested side is
    ' deleted once and rebuilt with Reverse; the side is measured, not assumed.
    Dim feature As Object, attempt As Long, reverseSide As Boolean, before As Double, grew As Boolean
1611     before = MeasuredExtreme(hemAxis, 1)
1612     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
1614         doc.ClearSelection2 True
1615         Pick Geom("edge", x, y, z, dx, dy, dz), False, 0
1616         callInputs = "Type=" & CStr(hemType) & " Position=Inside Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap))
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
1618         Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
1619         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
1620         grew = MeasuredExtreme(hemAxis, 1) > before + 0.001
1621         If grew = (hemSide > 0) Then Exit For
1622         If attempt = 1 Then Err.Raise 5, , "Hem folded away from the requested side with both Reverse values (" & callInputs & ")"
1623         RecordMitigation "hem-reverse-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
1625         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1627         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side hem selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
1629         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the hem folded the wrong way"
1630         reverseSide = True
    Next attempt
1632     If reverseSide Then fallbackSuccesses("hem-reverse-retry") = fallbackSuccesses("hem-reverse-retry") + 1
    stepLabel = currentIdentity & ": GetTypeName2"
1634     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
1635     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
1640     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
1641     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
1642         RecordMitigation "hem-edge-at-flange-top", False, True
1643         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
1649     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
1650     Set BreakCornerFeature = NewestFeature()
1651     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
1653     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
1659     Set FoldedFlatPattern = FindFeature("FlatPattern")
1660     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
1662     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
1663     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
1664     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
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
1676     along = distance: across = distance * Tan(angle)
1677     If wantFlipped Then
1678         wanted = across: other = along
    Else
1680         wanted = along: other = across
    End If
1682     flipBit = wantFlipped
1683     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
1685         doc.ClearSelection2 True
1686         Pick Geom("edge", ex, ey, ez, edx, edy, edz), False, 0
1687         callInputs = "InsertFeatureChamfer(" & CStr(IIf(flipBit, 5, 4)) & ", 1, " & NumberList(Array(distance, angle)) & ") ref face normal=" & NumberList(Array(fnx, fny, fnz)) & " flip option=" & CStr(flipBit)
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
1689         Set feature = doc.FeatureManager.InsertFeatureChamfer(IIf(flipBit, 5, 4), swChamferAngleDistance, distance, angle, 0#, 0#, 0#, 0#)
1690         If feature Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature: " & callInputs & SelectionSummary()
1691         Set face = Geom("face", fx, fy, fz, fnx, fny, fnz)
    stepLabel = currentIdentity & ": GetClosestPointOn"
1693         closeFlag = face.GetClosestPointOn(ex, ey, ez)
1694         measured = Sqr((closeFlag(0) - ex) ^ 2 + (closeFlag(1) - ey) ^ 2 + (closeFlag(2) - ez) ^ 2)
1695         If Abs(measured - wanted) <= 0.000001 Or Abs(along - across) <= 0.000000001 Then Exit For
1696         If attempt = 1 Or Abs(measured - other) > 0.000001 Then Err.Raise 5, , "Chamfer: the reference face is " & NumberList(Array(measured)) & " m from the chamfered edge, expected " & NumberList(Array(wanted)) & " m (distance on " & IIf(wantFlipped, "the other", "the reference") & " face) or " & NumberList(Array(other)) & " m (distance on the other face) (" & callInputs & ")"
1697         RecordMitigation "chamfer-ref-face-flip-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
1699         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1701         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side chamfer selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
1703         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the chamfer built on the wrong face"
1704         flipBit = Not flipBit
    Next attempt
1706     If attempt > 0 Then fallbackSuccesses("chamfer-ref-face-flip-retry") = fallbackSuccesses("chamfer-ref-face-flip-retry") + 1
1707     Set ChamferByReferenceFace = feature
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
1714     RecordMitigation "fillet3-variable-doc-example", True, True
1715     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1717     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
1719         doc.ClearSelection2 True
1720         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
1723     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
1724     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function VariableFilletFeatureData(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 5: both FeatureFillet3 shapes returned nothing (P04d/e). Feature-data
    ' route: CreateDefinition(swFmFillet) -> ISimpleFilletFeatureData2, Initialize
    ' (swFeatureFilletType_VariableRadius), the edge, one SetRadius per end-vertex
    ' item. The item-to-vertex mapping is checked, never assumed.
    Dim filletData As Object, edgeArray(0) As Object, edgeList As Variant, count As Long, index As Long
    Dim filletItem As Object, point As Variant, ends(1) As Object, endRadius(1) As Double, matched As Long, k As Long
    Dim assigned(1) As Boolean, failure As String
1735     RecordMitigation "fillet-variable-featuredata", True, True
1736     endRadius(0) = radii(LBound(radii)): endRadius(1) = radii(LBound(radii) + 1)
1737     callInputs = callInputs & "; doc-example retry (options 195, arrays 0) also returned no feature; featuredata: Type=VariableRadius edge radii(m) start,end=" & NumberList(Array(endRadius(0), endRadius(1)))
1738     If (options And 4) <> 0 Then Err.Raise 5, , "Variable fillet feature data has no transition-type member (ISimpleFilletFeatureData2); the straight transition cannot be set on this route (" & callInputs & ")"
    stepLabel = currentIdentity & ": ClearSelection2"
1740     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1742     Set filletData = doc.FeatureManager.CreateDefinition(swFmFillet)
1743     If filletData Is Nothing Then Err.Raise 5, , "CreateDefinition(swFmFillet) returned nothing: " & callInputs
    stepLabel = currentIdentity & ": Initialize"
1745     If Not filletData.Initialize(swFeatureFilletType_VariableRadius) Then Err.Raise 5, , "ISimpleFilletFeatureData2.Initialize(VariableRadius) returned False: " & callInputs
1746     Set edgeArray(0) = edge
1747     edgeList = edgeArray
    stepLabel = currentIdentity & ": Edges"
1749     filletData.Edges = edgeList
    stepLabel = currentIdentity & ": FilletItemsCount"
1751     count = filletData.FilletItemsCount
1752     If count <> 2 Then Err.Raise 5, , "Variable fillet feature data reports " & CStr(count) & " fillet items for one edge; two end-vertex items expected (" & callInputs & ")"
    stepLabel = currentIdentity & ": GetStartVertex"
1754     Set ends(0) = edge.GetStartVertex()
    stepLabel = currentIdentity & ": GetEndVertex"
1756     Set ends(1) = edge.GetEndVertex()
1757     For index = 0 To count - 1
    stepLabel = currentIdentity & ": GetFilletItemAtIndex"
1759         Set filletItem = filletData.GetFilletItemAtIndex(index)
1760         If filletItem Is Nothing Then Err.Raise 5, , "GetFilletItemAtIndex(" & CStr(index) & ") returned nothing"
1761         On Error Resume Next
    stepLabel = currentIdentity & ": GetPoint"
1763         point = filletItem.GetPoint()
1764         failure = Err.Description
1765         If Err.Number <> 0 Then point = Empty
1766         Err.Clear
1767         On Error GoTo 0
1768         If Not IsArray(point) Then Err.Raise 5, , "Fillet item " & CStr(index) & " is not a vertex (GetPoint failed: " & failure & "); cannot assign its radius (" & callInputs & ")"
1769         matched = -1
1770         For k = 0 To 1
    stepLabel = currentIdentity & ": GetPoint"
1772             If PointDistance(point, ends(k).GetPoint()) <= 0.0000001 Then matched = k
        Next k
1774         If matched < 0 Then Err.Raise 5, , "Fillet item " & CStr(index) & " matches no edge end (" & callInputs & ")"
1775         If assigned(matched) Then Err.Raise 5, , "Fillet item " & CStr(index) & " repeats an edge end (" & callInputs & ")"
1776         assigned(matched) = True
    stepLabel = currentIdentity & ": SetRadius"
1778         filletData.SetRadius filletItem, endRadius(matched)
    Next index
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1781     Set VariableFilletFeatureData = doc.FeatureManager.CreateFeature(filletData)
1782     If VariableFilletFeatureData Is Nothing Then
1783         callInputs = callInputs & "; CreateFeature(ISimpleFilletFeatureData2) returned no feature"
    Else
1785         fallbackSuccesses("fillet-variable-featuredata") = fallbackSuccesses("fillet-variable-featuredata") + 1
    End If
End Function

Private Function DesignId(ByVal index As Long) As String
1790     Select Case index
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
1894     Select Case index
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
        Case 48: Unsupported = "sheetmetal flange bend transition: IEdgeFlangeFeatureData has no bend-transition member (the documented members cover relief type, ratio, width and depth only); not mapped"
        Case 49: Unsupported = ""
        Case 50: Unsupported = ""
        Case 51: Unsupported = ""
        Case 52: Unsupported = ""
        Case 53: Unsupported = ""
        Case 54: Unsupported = ""
        Case 55: Unsupported = ""
        Case 56: Unsupported = ""
        Case 57: Unsupported = "sheetmetal hem double: ""its other values as they come"" are SolidWorks PropertyManager defaults that the API does not expose (InsertSheetMetalHem2 needs explicit length, gap, angle and radius); not guessed"
        Case 58: Unsupported = "sheetmetal hem teardrop: ""its other values as they come"" are SolidWorks PropertyManager defaults that the API does not expose (InsertSheetMetalHem2 needs explicit length, gap, angle and radius); not guessed"
        Case 59: Unsupported = "sheetmetal hem rolled: ""its other values as they come"" are SolidWorks PropertyManager defaults that the API does not expose (InsertSheetMetalHem2 needs explicit length, gap, angle and radius); not guessed"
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
        Case 87: Unsupported = "assembly constraint: tangent solution-side selection is not implemented"
        Case 88: Unsupported = "assembly constraint: tangent solution-side selection is not implemented"
        Case 89: Unsupported = ""
        Case 90: Unsupported = ""
        Case 91: Unsupported = "app_specific configuration: native feature/state adapter is not implemented"
        Case 92: Unsupported = "app_specific configuration: native feature/state adapter is not implemented"
        Case 93: Unsupported = "app_specific display_state: native feature/state adapter is not implemented"
        Case 94: Unsupported = "app_specific display_state: native feature/state adapter is not implemented"
        Case 95: Unsupported = ""
        Case 96: Unsupported = ""
        Case 97: Unsupported = ""
        Case 98: Unsupported = "drawing: sheet templates, projected views, model dimensions and DXF export adapter are not implemented"
    End Select
End Function

Private Function VersionGate(ByVal index As Long, ByVal major As Long) As String
1998     Select Case index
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
2010     Select Case index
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
2114     checkFailures = ""
2115     checkReport = ""
2116     Select Case index
        Case 0
2118             ExpectVolume 6000.0#
2119             ExpectBound 0, -1, -10.0#
2120             ExpectBound 1, -1, -15.0#
2121             ExpectBound 2, -1, 0.0#
2122             ExpectBound 0, 1, 10.0#
2123             ExpectBound 1, 1, 15.0#
2124             ExpectBound 2, 1, 10.0#
        Case 1
2126             ExpectVolume 7200.0#
2127             ExpectBound 0, -1, -10.0#
2128             ExpectBound 1, -1, -15.0#
2129             ExpectBound 2, -1, 0.0#
2130             ExpectBound 0, 1, 10.0#
2131             ExpectBound 1, 1, 15.0#
2132             ExpectBound 2, 1, 12.0#
        Case 2
2134             ExpectVolume 62831.85#
2135             ExpectBound 0, -1, -30.0#
2136             ExpectBound 1, -1, -30.0#
2137             ExpectBound 2, -1, 0.0#
2138             ExpectBound 0, 1, 30.0#
2139             ExpectBound 1, 1, 30.0#
2140             ExpectBound 2, 1, 40.0#
        Case 3
2142             ExpectVolume 47123.89#
2143             ExpectBound 2, -1, 0.0#
2144             ExpectBound 2, 1, 40.0#
        Case 4
2146             ExpectVolume 5803.65#
2147             ExpectBound 0, -1, -10.0#
2148             ExpectBound 1, -1, -15.0#
2149             ExpectBound 2, -1, 0.0#
2150             ExpectBound 0, 1, 10.0#
2151             ExpectBound 1, 1, 15.0#
2152             ExpectBound 2, 1, 10.0#
        Case 5
2154             ExpectVolume 5671.7#
2155             ExpectBound 0, -1, -10.0#
2156             ExpectBound 1, -1, -15.0#
2157             ExpectBound 2, -1, 0.0#
2158             ExpectBound 0, 1, 10.0#
2159             ExpectBound 1, 1, 15.0#
2160             ExpectBound 2, 1, 10.0#
        Case 6
2162             ExpectVolume 5991.42#
2163             ExpectBound 0, -1, -10.0#
2164             ExpectBound 1, -1, -15.0#
2165             ExpectBound 2, -1, 0.0#
2166             ExpectBound 0, 1, 10.0#
2167             ExpectBound 1, 1, 15.0#
2168             ExpectBound 2, 1, 10.0#
        Case 7
2170             ExpectVolume 5980.69#
2171             ExpectBound 0, -1, -10.0#
2172             ExpectBound 1, -1, -15.0#
2173             ExpectBound 2, -1, 0.0#
2174             ExpectBound 0, 1, 10.0#
2175             ExpectBound 1, 1, 15.0#
2176             ExpectBound 2, 1, 10.0#
        Case 8
2178             ExpectVolume 5982.83#
2179             ExpectBound 0, -1, -10.0#
2180             ExpectBound 1, -1, -15.0#
2181             ExpectBound 2, -1, 0.0#
2182             ExpectBound 0, 1, 10.0#
2183             ExpectBound 1, 1, 15.0#
2184             ExpectBound 2, 1, 10.0#
        Case 9
2186             ExpectBound 0, -1, -10.0#
2187             ExpectBound 1, -1, -15.0#
2188             ExpectBound 2, -1, 0.0#
2189             ExpectBound 0, 1, 10.0#
2190             ExpectBound 1, 1, 15.0#
2191             ExpectBound 2, 1, 10.0#
        Case 10
2193             ExpectBound 0, -1, -10.0#
2194             ExpectBound 1, -1, -15.0#
2195             ExpectBound 2, -1, 0.0#
2196             ExpectBound 0, 1, 10.0#
2197             ExpectBound 1, 1, 15.0#
2198             ExpectBound 2, 1, 10.0#
        Case 11
2200             ExpectVolume 5990.0#
2201             ExpectBound 0, -1, -10.0#
2202             ExpectBound 1, -1, -15.0#
2203             ExpectBound 2, -1, 0.0#
2204             ExpectBound 0, 1, 10.0#
2205             ExpectBound 1, 1, 15.0#
2206             ExpectBound 2, 1, 10.0#
        Case 12
2208             ExpectVolume 5977.5#
2209             ExpectBound 0, -1, -10.0#
2210             ExpectBound 1, -1, -15.0#
2211             ExpectBound 2, -1, 0.0#
2212             ExpectBound 0, 1, 10.0#
2213             ExpectBound 1, 1, 15.0#
2214             ExpectBound 2, 1, 10.0#
        Case 13
2216             ExpectVolume 5980.0#
2217             ExpectBound 0, -1, -10.0#
2218             ExpectBound 1, -1, -15.0#
2219             ExpectBound 2, -1, 0.0#
2220             ExpectBound 0, 1, 10.0#
2221             ExpectBound 1, 1, 15.0#
2222             ExpectBound 2, 1, 10.0#
        Case 14
2224             ExpectVolume 5980.0#
2225             ExpectBound 0, -1, -10.0#
2226             ExpectBound 1, -1, -15.0#
2227             ExpectBound 2, -1, 0.0#
2228             ExpectBound 0, 1, 10.0#
2229             ExpectBound 1, 1, 15.0#
2230             ExpectBound 2, 1, 10.0#
        Case 15
2232             ExpectVolume 5976.91#
2233             ExpectBound 0, -1, -10.0#
2234             ExpectBound 1, -1, -15.0#
2235             ExpectBound 2, -1, 0.0#
2236             ExpectBound 0, 1, 10.0#
2237             ExpectBound 1, 1, 15.0#
2238             ExpectBound 2, 1, 10.0#
        Case 16
2240             ExpectVolume 5976.91#
2241             ExpectBound 0, -1, -10.0#
2242             ExpectBound 1, -1, -15.0#
2243             ExpectBound 2, -1, 0.0#
2244             ExpectBound 0, 1, 10.0#
2245             ExpectBound 1, 1, 15.0#
2246             ExpectBound 2, 1, 10.0#
        Case 17
2248             ExpectVolume 2098.5#
2249             ExpectBound 0, -1, -10.0#
2250             ExpectBound 1, -1, -15.0#
2251             ExpectBound 2, -1, 0.0#
2252             ExpectBound 0, 1, 10.0#
2253             ExpectBound 1, 1, 15.0#
2254             ExpectBound 2, 1, 10.0#
        Case 18
2256             ExpectVolume 2672.0#
2257             ExpectBound 0, -1, -10.0#
2258             ExpectBound 1, -1, -15.0#
2259             ExpectBound 2, -1, 0.0#
2260             ExpectBound 0, 1, 10.0#
2261             ExpectBound 1, 1, 15.0#
2262             ExpectBound 2, 1, 10.0#
        Case 19
2264             ExpectVolume 11623.01#
2265             ExpectBound 0, -1, 0.0#
2266             ExpectBound 1, -1, 0.0#
2267             ExpectBound 2, -1, 0.0#
2268             ExpectBound 0, 1, 60.0#
2269             ExpectBound 1, 1, 40.0#
2270             ExpectBound 2, 1, 5.0#
        Case 20
2272             ExpectVolume 11497.35#
2273             ExpectBound 0, -1, 0.0#
2274             ExpectBound 1, -1, 0.0#
2275             ExpectBound 2, -1, 0.0#
2276             ExpectBound 0, 1, 60.0#
2277             ExpectBound 1, 1, 40.0#
2278             ExpectBound 2, 1, 5.0#
        Case 21
2280             ExpectVolume 13288.94#
2281             ExpectBound 0, -1, -30.0#
2282             ExpectBound 1, -1, -30.0#
2283             ExpectBound 2, -1, 0.0#
2284             ExpectBound 0, 1, 30.0#
2285             ExpectBound 1, 1, 30.0#
2286             ExpectBound 2, 1, 5.0#
        Case 22
2288             ExpectVolume 13006.19#
2289             ExpectBound 0, -1, -30.0#
2290             ExpectBound 1, -1, -30.0#
2291             ExpectBound 2, -1, 0.0#
2292             ExpectBound 0, 1, 30.0#
2293             ExpectBound 1, 1, 30.0#
2294             ExpectBound 2, 1, 5.0#
        Case 23
2296             ExpectVolume 6250.0#
2297             ExpectBound 0, -1, -10.0#
2298             ExpectBound 1, -1, -20.0#
2299             ExpectBound 2, -1, 0.0#
2300             ExpectBound 0, 1, 10.0#
2301             ExpectBound 1, 1, 20.0#
2302             ExpectBound 2, 1, 10.0#
        Case 24
2304             ExpectVolume 6300.0#
2305             ExpectBound 0, -1, -10.0#
2306             ExpectBound 1, -1, -20.0#
2307             ExpectBound 2, -1, 0.0#
2308             ExpectBound 0, 1, 10.0#
2309             ExpectBound 1, 1, 20.0#
2310             ExpectBound 2, 1, 10.0#
        Case 25
2312             ExpectVolume 825.71#
        Case 26
2314             ExpectVolume 1290.17#
        Case 27
2316             ExpectBound 0, -1, -10.0#
2317             ExpectBound 1, -1, -10.0#
2318             ExpectBound 2, -1, 0.0#
2319             ExpectBound 0, 1, 10.0#
2320             ExpectBound 1, 1, 10.0#
2321             ExpectBound 2, 1, 30.0#
        Case 28
2323             ExpectBound 0, -1, -10.0#
2324             ExpectBound 1, -1, -10.0#
2325             ExpectBound 2, -1, 0.0#
2326             ExpectBound 0, 1, 10.0#
2327             ExpectBound 1, 1, 10.0#
2328             ExpectBound 2, 1, 40.0#
        Case 29
2330             ExpectVolume 6000.0#
2331             ExpectSize 0, 20.0#
2332             ExpectSize 1, 30.0#
2333             ExpectSize 2, 10.0#
        Case 30
2335             ExpectVolume 9375.0#
2336             ExpectSize 0, 25.0#
2337             ExpectSize 1, 30.0#
2338             ExpectSize 2, 12.5#
        Case 31
2340             ExpectVolume 392.7#
2341             ExpectBound 0, -1, -5.0#
2342             ExpectBound 1, -1, -5.0#
2343             ExpectBound 2, -1, 15.0#
2344             ExpectBound 0, 1, 5.0#
2345             ExpectBound 1, 1, 5.0#
2346             ExpectBound 2, 1, 20.0#
        Case 32
2348             ExpectVolume 392.7#
2349             ExpectBound 0, -1, -5.0#
2350             ExpectBound 1, -1, -5.0#
2351             ExpectBound 2, -1, 20.0#
2352             ExpectBound 0, 1, 5.0#
2353             ExpectBound 1, 1, 5.0#
2354             ExpectBound 2, 1, 25.0#
        Case 33
2356             ExpectVolume 299.43#
        Case 34
2358             ExpectVolume 318.09#
        Case 35
2360             ExpectVolume 6000.0#
2361             ExpectBound 0, -1, -10.0#
2362             ExpectBound 1, -1, -15.0#
2363             ExpectBound 2, -1, 0.0#
2364             ExpectBound 0, 1, 10.0#
2365             ExpectBound 1, 1, 15.0#
2366             ExpectBound 2, 1, 10.0#
        Case 36
2368             ExpectVolume 6000.0#
2369             ExpectBound 0, -1, -10.0#
2370             ExpectBound 1, -1, -15.0#
2371             ExpectBound 2, -1, 0.0#
2372             ExpectBound 0, 1, 10.0#
2373             ExpectBound 1, 1, 15.0#
2374             ExpectBound 2, 1, 10.0#
        Case 37
2376             ExpectVolume 392.7#
2377             ExpectSize 0, 5.0#
2378             ExpectSize 1, 5.0#
2379             ExpectSize 2, 20.0#
        Case 38
2381             ExpectVolume 12000.0#
2382             ExpectBound 0, -1, 0.0#
2383             ExpectBound 1, -1, 0.0#
2384             ExpectBound 2, -1, 0.0#
2385             ExpectBound 0, 1, 100.0#
2386             ExpectBound 1, 1, 60.0#
2387             ExpectBound 2, 1, 2.0#
2388             ExpectSheet "bend_radius", 1.0#
2389             ExpectSheet "k_factor", 0.44#
2390             ExpectSheet "thickness", 2.0#
        Case 39
2392             ExpectVolume 15000.0#
2393             ExpectBound 0, -1, 0.0#
2394             ExpectBound 1, -1, 0.0#
2395             ExpectBound 2, -1, 0.0#
2396             ExpectBound 0, 1, 100.0#
2397             ExpectBound 1, 1, 60.0#
2398             ExpectBound 2, 1, 2.5#
2399             ExpectSheet "bend_radius", 1.0#
2400             ExpectSheet "k_factor", 0.44#
2401             ExpectSheet "thickness", 2.5#
        Case 40
2403             ExpectVolume 15428.32#
2404             ExpectBound 0, -1, 0.0#
2405             ExpectBound 1, -1, 0.0#
2406             ExpectBound 2, -1, 0.0#
2407             ExpectBound 0, 1, 100.0#
2408             ExpectBound 2, 1, 20.0#
2409             ExpectSheet "bend_radius", 1.0#
2410             ExpectSheet "k_factor", 0.44#
2411             ExpectSheet "thickness", 2.0#
        Case 41
2413             ExpectVolume 16428.32#
2414             ExpectBound 0, -1, 0.0#
2415             ExpectBound 1, -1, 0.0#
2416             ExpectBound 2, -1, 0.0#
2417             ExpectBound 0, 1, 100.0#
2418             ExpectBound 2, 1, 25.0#
2419             ExpectSheet "bend_radius", 1.0#
2420             ExpectSheet "k_factor", 0.44#
2421             ExpectSheet "thickness", 2.0#
        Case 42
2423             ExpectSheet "bend_radius", 1.0#
2424             ExpectSheet "k_factor", 0.44#
2425             ExpectSheet "thickness", 2.0#
        Case 43
2427             ExpectSheet "bend_radius", 1.0#
2428             ExpectSheet "k_factor", 0.44#
2429             ExpectSheet "thickness", 2.0#
        Case 44
2431             ExpectSheet "bend_radius", 1.0#
2432             ExpectSheet "k_factor", 0.44#
2433             ExpectSheet "thickness", 2.0#
        Case 45
2435             ExpectBound 0, -1, 0.0#
2436             ExpectBound 1, -1, 0.0#
2437             ExpectBound 2, -1, 0.0#
2438             ExpectBound 0, 1, 100.0#
2439             ExpectBound 2, 1, 20.0#
2440             ExpectSheet "bend_radius", 1.0#
2441             ExpectSheet "k_factor", 0.44#
2442             ExpectSheet "thickness", 2.0#
        Case 46
2444             ExpectBound 0, -1, 0.0#
2445             ExpectBound 1, -1, 0.0#
2446             ExpectBound 2, -1, 0.0#
2447             ExpectBound 0, 1, 100.0#
2448             ExpectBound 2, 1, 20.0#
2449             ExpectSheet "bend_radius", 1.0#
2450             ExpectSheet "k_factor", 0.44#
2451             ExpectSheet "thickness", 2.0#
        Case 47
2453             ExpectVolume 15428.32#
2454             ExpectBound 0, -1, 0.0#
2455             ExpectBound 1, -1, 0.0#
2456             ExpectBound 2, -1, 0.0#
2457             ExpectBound 0, 1, 100.0#
2458             ExpectBound 2, 1, 20.0#
2459             ExpectSheet "bend_radius", 1.0#
2460             ExpectSheet "k_factor", 0.44#
2461             ExpectSheet "thickness", 2.0#
        Case 49
2463             ExpectBound 0, -1, 0.0#
2464             ExpectBound 1, -1, 0.0#
2465             ExpectBound 2, -1, 0.0#
2466             ExpectBound 2, 1, 20.0#
2467             ExpectSheet "bend_radius", 1.0#
2468             ExpectSheet "k_factor", 0.44#
2469             ExpectSheet "thickness", 2.0#
        Case 50
2471             ExpectBound 0, -1, 0.0#
2472             ExpectBound 1, -1, 0.0#
2473             ExpectBound 2, -1, 0.0#
2474             ExpectBound 2, 1, 20.0#
2475             ExpectSheet "bend_radius", 1.0#
2476             ExpectSheet "k_factor", 0.44#
2477             ExpectSheet "thickness", 2.0#
        Case 51
2479             ExpectBound 0, -1, 0.0#
2480             ExpectBound 1, -1, 0.0#
2481             ExpectBound 2, -1, 0.0#
2482             ExpectBound 2, 1, 20.0#
2483             ExpectSheet "bend_radius", 1.0#
2484             ExpectSheet "k_factor", 0.44#
2485             ExpectSheet "thickness", 2.0#
        Case 52
2487             ExpectBound 0, -1, 0.0#
2488             ExpectBound 1, -1, 0.0#
2489             ExpectBound 2, -1, 0.0#
2490             ExpectBound 2, 1, 20.0#
2491             ExpectSheet "bend_radius", 1.0#
2492             ExpectSheet "k_factor", 0.44#
2493             ExpectSheet "thickness", 2.0#
        Case 53
2495             ExpectBound 0, -1, 0.0#
2496             ExpectBound 1, -1, 0.0#
2497             ExpectBound 2, -1, 0.0#
2498             ExpectBound 2, 1, 20.0#
2499             ExpectSheet "bend_radius", 1.0#
2500             ExpectSheet "k_factor", 0.44#
2501             ExpectSheet "thickness", 2.0#
        Case 54
2503             ExpectBound 0, -1, 0.0#
2504             ExpectBound 1, -1, 0.0#
2505             ExpectBound 2, -1, 0.0#
2506             ExpectBound 2, 1, 20.0#
2507             ExpectSheet "bend_radius", 1.0#
2508             ExpectSheet "k_factor", 0.44#
2509             ExpectSheet "thickness", 2.0#
        Case 55
2511             ExpectVolume 16970.8#
2512             ExpectSheet "bend_radius", 1.0#
2513             ExpectSheet "k_factor", 0.44#
2514             ExpectSheet "thickness", 2.0#
        Case 56
2516             ExpectVolume 17027.88#
2517             ExpectSheet "bend_radius", 1.0#
2518             ExpectSheet "k_factor", 0.44#
2519             ExpectSheet "thickness", 2.0#
        Case 60
2521             ExpectVolume 16970.8#
2522             ExpectSheet "bend_radius", 1.0#
2523             ExpectSheet "k_factor", 0.44#
2524             ExpectSheet "thickness", 2.0#
        Case 61
2526             ExpectSheet "bend_radius", 1.0#
2527             ExpectSheet "k_factor", 0.44#
2528             ExpectSheet "thickness", 2.0#
        Case 62
2530             ExpectBound 0, -1, 0.0#
2531             ExpectBound 1, -1, 0.0#
2532             ExpectBound 2, -1, 0.0#
2533             ExpectBound 2, 1, 20.0#
2534             ExpectSheet "bend_radius", 1.0#
2535             ExpectSheet "k_factor", 0.44#
2536             ExpectSheet "thickness", 2.0#
        Case 63
2538             ExpectVolume 15428.32#
2539             ExpectSheet "bend_radius", 1.0#
2540             ExpectSheet "k_factor", 0.44#
2541             ExpectSheet "thickness", 2.0#
        Case 64
2543             ExpectVolume 15428.32#
2544             ExpectSheet "bend_radius", 1.0#
2545             ExpectSheet "k_factor", 0.44#
2546             ExpectSheet "thickness", 2.0#
        Case 65
2548             ExpectVolume 15428.32#
2549             ExpectSheet "bend_radius", 1.0#
2550             ExpectSheet "k_factor", 0.44#
2551             ExpectSheet "thickness", 2.0#
        Case 66
2553             ExpectVolume 15428.32#
2554             ExpectSheet "bend_radius", 1.0#
2555             ExpectSheet "k_factor", 0.44#
2556             ExpectSheet "thickness", 2.0#
        Case 67
2558             ExpectVolume 11996.14#
2559             ExpectBound 0, -1, 0.0#
2560             ExpectBound 1, -1, 0.0#
2561             ExpectBound 2, -1, 0.0#
2562             ExpectBound 0, 1, 100.0#
2563             ExpectBound 1, 1, 60.0#
2564             ExpectBound 2, 1, 2.0#
2565             ExpectSheet "bend_radius", 1.0#
2566             ExpectSheet "k_factor", 0.44#
2567             ExpectSheet "thickness", 2.0#
        Case 68
2569             ExpectVolume 11989.27#
2570             ExpectBound 0, -1, 0.0#
2571             ExpectBound 1, -1, 0.0#
2572             ExpectBound 2, -1, 0.0#
2573             ExpectBound 0, 1, 100.0#
2574             ExpectBound 1, 1, 60.0#
2575             ExpectBound 2, 1, 2.0#
2576             ExpectSheet "bend_radius", 1.0#
2577             ExpectSheet "k_factor", 0.44#
2578             ExpectSheet "thickness", 2.0#
        Case 69
2580             ExpectVolume 11984.55#
2581             ExpectBound 0, -1, 0.0#
2582             ExpectBound 1, -1, 0.0#
2583             ExpectBound 2, -1, 0.0#
2584             ExpectBound 0, 1, 100.0#
2585             ExpectBound 1, 1, 60.0#
2586             ExpectBound 2, 1, 2.0#
2587             ExpectSheet "bend_radius", 1.0#
2588             ExpectSheet "k_factor", 0.44#
2589             ExpectSheet "thickness", 2.0#
        Case 70
2591             ExpectVolume 11943.45#
2592             ExpectBound 0, -1, 0.0#
2593             ExpectBound 1, -1, 0.0#
2594             ExpectBound 2, -1, 0.0#
2595             ExpectBound 0, 1, 100.0#
2596             ExpectBound 1, 1, 60.0#
2597             ExpectBound 2, 1, 2.0#
2598             ExpectSheet "bend_radius", 1.0#
2599             ExpectSheet "k_factor", 0.44#
2600             ExpectSheet "thickness", 2.0#
        Case 71
2602             ExpectVolume 11830.35#
2603             ExpectBound 0, -1, 0.0#
2604             ExpectBound 1, -1, 0.0#
2605             ExpectBound 2, -1, 0.0#
2606             ExpectBound 0, 1, 100.0#
2607             ExpectBound 1, 1, 60.0#
2608             ExpectBound 2, 1, 2.0#
2609             ExpectSheet "bend_radius", 1.0#
2610             ExpectSheet "k_factor", 0.44#
2611             ExpectSheet "thickness", 2.0#
        Case 72
2613             ExpectVolume 11660.71#
2614             ExpectBound 0, -1, 0.0#
2615             ExpectBound 1, -1, 0.0#
2616             ExpectBound 2, -1, 0.0#
2617             ExpectBound 0, 1, 100.0#
2618             ExpectBound 1, 1, 60.0#
2619             ExpectBound 2, 1, 2.0#
2620             ExpectSheet "bend_radius", 1.0#
2621             ExpectSheet "k_factor", 0.44#
2622             ExpectSheet "thickness", 2.0#
        Case 73
2624             ExpectVolume 11660.71#
2625             ExpectBound 0, -1, 0.0#
2626             ExpectBound 1, -1, 0.0#
2627             ExpectBound 2, -1, 0.0#
2628             ExpectBound 0, 1, 100.0#
2629             ExpectBound 1, 1, 60.0#
2630             ExpectBound 2, 1, 2.0#
2631             ExpectSheet "bend_radius", 1.0#
2632             ExpectSheet "k_factor", 0.44#
2633             ExpectSheet "thickness", 2.0#
        Case 97
2635             ExpectVolume 9608.63#
2636             ExpectBound 0, -1, 0.0#
2637             ExpectBound 1, -1, 0.0#
2638             ExpectBound 2, -1, 0.0#
2639             ExpectBound 0, 1, 40.0#
2640             ExpectBound 1, 1, 30.0#
2641             ExpectBound 2, 1, 30.0#
    End Select
2643     FinishChecks
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
2647     Select Case index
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

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
2751     Select Case index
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
2827             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2828             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
2830             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2831             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
2833             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2834             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
2836             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2837             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
2839             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2840             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
2842             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2843             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
2845             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2846             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
2848             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2849             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
2851             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2852             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
2854             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2855             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
2857             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2858             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
2860             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
2861             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
2863             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
2864             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
2866             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2867             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
2869             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2870             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
2872             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2873             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
2875             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2876             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
2878             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2879             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
2881             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2882             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
2884             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2885             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
2887             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2888             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
2890             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2891             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
2893             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2894             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
        Case 98
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2905     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2908     doc.ClearSelection2 True
2909     StartSketch "XY", Nothing, 0.0#
2910     p = LocalPoint(0.0#, 0.0#, 0.0#)
2911     q = p
2912     p(0) = p(0) - 0.01#
2913     p(1) = p(1) - 0.015#
2914     q(0) = q(0) + 0.01#
2915     q(1) = q(1) + 0.015#
2916     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2917     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2919     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2920     EndEntity
2921     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2922     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2923     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2925     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2927     doc.SketchManager.InsertSketch True
2928     Set feature = NewestFeature()
2929     Remember "0", feature
2930     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2933     doc.ClearSelection2 True
2934     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2936     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2938     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2939     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2947     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2950     doc.ClearSelection2 True
2951     StartSketch "XY", Nothing, 0.0#
2952     p = LocalPoint(0.0#, 0.0#, 0.0#)
2953     q = p
2954     p(0) = p(0) - 0.01#
2955     p(1) = p(1) - 0.015#
2956     q(0) = q(0) + 0.01#
2957     q(1) = q(1) + 0.015#
2958     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2959     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2961     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2962     EndEntity
2963     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2964     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2965     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2967     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2969     doc.SketchManager.InsertSketch True
2970     Set feature = NewestFeature()
2971     Remember "0", feature
2972     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2973     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2975     doc.ClearSelection2 True
2976     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2978     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2980     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2981     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
2990     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
2991     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2993     doc.ClearSelection2 True
2994     StartSketch "XZ", Nothing, 0.0#
2995     p = LocalPoint(0.02#, 0.0#, 0.0#)
2996     q = LocalPoint(0.03#, 0.0#, 0.04#)
2997     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2998     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3000     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3001     EndEntity
3002     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3003     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3004     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3006     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3008     doc.SketchManager.InsertSketch True
3009     Set feature = NewestFeature()
3010     Remember "0", feature
3011     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
3012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3014     doc.ClearSelection2 True
3015     Set feature = Ref("last")
3016     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
3018     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3020     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3022     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
3024     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
3025     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
3034     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
3035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3037     doc.ClearSelection2 True
3038     StartSketch "XZ", Nothing, 0.0#
3039     p = LocalPoint(0.02#, 0.0#, 0.0#)
3040     q = LocalPoint(0.03#, 0.0#, 0.04#)
3041     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3042     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3044     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3045     EndEntity
3046     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3047     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3048     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3050     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3052     doc.SketchManager.InsertSketch True
3053     Set feature = NewestFeature()
3054     Remember "0", feature
3055     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
3056     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3058     doc.ClearSelection2 True
3059     Set feature = Ref("last")
3060     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
3062     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3064     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3066     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
3068     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
3069     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
3078     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3079     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3081     doc.ClearSelection2 True
3082     StartSketch "XY", Nothing, 0.0#
3083     p = LocalPoint(0.0#, 0.0#, 0.0#)
3084     q = p
3085     p(0) = p(0) - 0.01#
3086     p(1) = p(1) - 0.015#
3087     q(0) = q(0) + 0.01#
3088     q(1) = q(1) + 0.015#
3089     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3090     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3092     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3093     EndEntity
3094     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3095     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3096     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3098     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3100     doc.SketchManager.InsertSketch True
3101     Set feature = NewestFeature()
3102     Remember "0", feature
3103     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3104     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3106     doc.ClearSelection2 True
3107     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3109     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3111     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3112     Remember "1", feature
3113     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3116     doc.ClearSelection2 True
3117     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
3118     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3120     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3121     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
3130     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3131     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3133     doc.ClearSelection2 True
3134     StartSketch "XY", Nothing, 0.0#
3135     p = LocalPoint(0.0#, 0.0#, 0.0#)
3136     q = p
3137     p(0) = p(0) - 0.01#
3138     p(1) = p(1) - 0.015#
3139     q(0) = q(0) + 0.01#
3140     q(1) = q(1) + 0.015#
3141     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3142     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3144     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3145     EndEntity
3146     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3147     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3148     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3150     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3152     doc.SketchManager.InsertSketch True
3153     Set feature = NewestFeature()
3154     Remember "0", feature
3155     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3158     doc.ClearSelection2 True
3159     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3161     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3163     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3164     Remember "1", feature
3165     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3166     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3168     doc.ClearSelection2 True
3169     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
3170     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3172     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
3173     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3181     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3184     doc.ClearSelection2 True
3185     StartSketch "XY", Nothing, 0.0#
3186     p = LocalPoint(0.0#, 0.0#, 0.0#)
3187     q = p
3188     p(0) = p(0) - 0.01#
3189     p(1) = p(1) - 0.015#
3190     q(0) = q(0) + 0.01#
3191     q(1) = q(1) + 0.015#
3192     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3193     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3195     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3196     EndEntity
3197     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3198     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3199     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3201     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3203     doc.SketchManager.InsertSketch True
3204     Set feature = NewestFeature()
3205     Remember "0", feature
3206     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3207     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3209     doc.ClearSelection2 True
3210     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3212     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3214     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3215     Remember "1", feature
3216     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
3217     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3219     doc.ClearSelection2 True
3220     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3222     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
3223     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3224     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3232     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3233     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3235     doc.ClearSelection2 True
3236     StartSketch "XY", Nothing, 0.0#
3237     p = LocalPoint(0.0#, 0.0#, 0.0#)
3238     q = p
3239     p(0) = p(0) - 0.01#
3240     p(1) = p(1) - 0.015#
3241     q(0) = q(0) + 0.01#
3242     q(1) = q(1) + 0.015#
3243     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3244     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3246     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3247     EndEntity
3248     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3249     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3250     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3252     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3254     doc.SketchManager.InsertSketch True
3255     Set feature = NewestFeature()
3256     Remember "0", feature
3257     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3260     doc.ClearSelection2 True
3261     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3263     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3265     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3266     Remember "1", feature
3267     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
3268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3270     doc.ClearSelection2 True
3271     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3273     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
3274     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3275     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3283     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3286     doc.ClearSelection2 True
3287     StartSketch "XY", Nothing, 0.0#
3288     p = LocalPoint(0.0#, 0.0#, 0.0#)
3289     q = p
3290     p(0) = p(0) - 0.01#
3291     p(1) = p(1) - 0.015#
3292     q(0) = q(0) + 0.01#
3293     q(1) = q(1) + 0.015#
3294     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3295     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3297     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3298     EndEntity
3299     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3300     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3301     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3303     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3305     doc.SketchManager.InsertSketch True
3306     Set feature = NewestFeature()
3307     Remember "0", feature
3308     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3309     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3311     doc.ClearSelection2 True
3312     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3314     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3316     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3317     Remember "1", feature
3318     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
3319     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3321     doc.ClearSelection2 True
3322     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
3323     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3325     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
3326     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3327     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
3337     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3340     doc.ClearSelection2 True
3341     StartSketch "XY", Nothing, 0.0#
3342     p = LocalPoint(0.0#, 0.0#, 0.0#)
3343     q = p
3344     p(0) = p(0) - 0.01#
3345     p(1) = p(1) - 0.015#
3346     q(0) = q(0) + 0.01#
3347     q(1) = q(1) + 0.015#
3348     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3349     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3351     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3352     EndEntity
3353     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3354     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3355     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3357     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3359     doc.SketchManager.InsertSketch True
3360     Set feature = NewestFeature()
3361     Remember "0", feature
3362     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3363     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3365     doc.ClearSelection2 True
3366     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3368     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3370     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3371     Remember "1", feature
3372     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
3373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3375     doc.ClearSelection2 True
3376     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
3377     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
3378     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3380     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
3381     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
3382     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
3383     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
3384     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
3394     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3397     doc.ClearSelection2 True
3398     StartSketch "XY", Nothing, 0.0#
3399     p = LocalPoint(0.0#, 0.0#, 0.0#)
3400     q = p
3401     p(0) = p(0) - 0.01#
3402     p(1) = p(1) - 0.015#
3403     q(0) = q(0) + 0.01#
3404     q(1) = q(1) + 0.015#
3405     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3406     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3408     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3409     EndEntity
3410     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3411     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3412     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3414     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3416     doc.SketchManager.InsertSketch True
3417     Set feature = NewestFeature()
3418     Remember "0", feature
3419     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3422     doc.ClearSelection2 True
3423     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3425     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3427     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3428     Remember "1", feature
3429     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
3430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3432     doc.ClearSelection2 True
3433     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
3434     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
3435     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3437     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
3438     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
3439     If feature Is Nothing Then Set feature = VariableFilletFeatureData(segment, radii, 33)
3440     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
3441     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3449     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3452     doc.ClearSelection2 True
3453     StartSketch "XY", Nothing, 0.0#
3454     p = LocalPoint(0.0#, 0.0#, 0.0#)
3455     q = p
3456     p(0) = p(0) - 0.01#
3457     p(1) = p(1) - 0.015#
3458     q(0) = q(0) + 0.01#
3459     q(1) = q(1) + 0.015#
3460     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3461     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3463     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3464     EndEntity
3465     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3466     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3467     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3469     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3471     doc.SketchManager.InsertSketch True
3472     Set feature = NewestFeature()
3473     Remember "0", feature
3474     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3475     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3477     doc.ClearSelection2 True
3478     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3480     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3482     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3483     Remember "1", feature
3484     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
3485     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3487     doc.ClearSelection2 True
3488     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3490     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
3491     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3492     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3500     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3501     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3503     doc.ClearSelection2 True
3504     StartSketch "XY", Nothing, 0.0#
3505     p = LocalPoint(0.0#, 0.0#, 0.0#)
3506     q = p
3507     p(0) = p(0) - 0.01#
3508     p(1) = p(1) - 0.015#
3509     q(0) = q(0) + 0.01#
3510     q(1) = q(1) + 0.015#
3511     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3512     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3514     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3515     EndEntity
3516     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3517     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3518     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3520     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3522     doc.SketchManager.InsertSketch True
3523     Set feature = NewestFeature()
3524     Remember "0", feature
3525     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3526     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3528     doc.ClearSelection2 True
3529     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3531     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3533     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3534     Remember "1", feature
3535     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
3536     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3538     doc.ClearSelection2 True
3539     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3541     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
3542     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3543     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3551     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3552     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3554     doc.ClearSelection2 True
3555     StartSketch "XY", Nothing, 0.0#
3556     p = LocalPoint(0.0#, 0.0#, 0.0#)
3557     q = p
3558     p(0) = p(0) - 0.01#
3559     p(1) = p(1) - 0.015#
3560     q(0) = q(0) + 0.01#
3561     q(1) = q(1) + 0.015#
3562     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3563     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3565     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3566     EndEntity
3567     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3568     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3569     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3571     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3573     doc.SketchManager.InsertSketch True
3574     Set feature = NewestFeature()
3575     Remember "0", feature
3576     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3579     doc.ClearSelection2 True
3580     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3582     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3584     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3585     Remember "1", feature
3586     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
3587     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3589     doc.ClearSelection2 True
3590     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
3591     If swMajor >= 34 Then
3592         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3594         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3597         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
3599     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3600     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3608     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3609     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3611     doc.ClearSelection2 True
3612     StartSketch "XY", Nothing, 0.0#
3613     p = LocalPoint(0.0#, 0.0#, 0.0#)
3614     q = p
3615     p(0) = p(0) - 0.01#
3616     p(1) = p(1) - 0.015#
3617     q(0) = q(0) + 0.01#
3618     q(1) = q(1) + 0.015#
3619     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3620     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3622     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3623     EndEntity
3624     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3625     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3626     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3628     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3630     doc.SketchManager.InsertSketch True
3631     Set feature = NewestFeature()
3632     Remember "0", feature
3633     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3634     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3636     doc.ClearSelection2 True
3637     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3639     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3641     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3642     Remember "1", feature
3643     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
3644     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3646     doc.ClearSelection2 True
3647     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
3648     If swMajor >= 34 Then
3649         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3651         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3654         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
3656     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3657     Remember "2", feature
End Sub

Private Sub Build15()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3665     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3668     doc.ClearSelection2 True
3669     StartSketch "XY", Nothing, 0.0#
3670     p = LocalPoint(0.0#, 0.0#, 0.0#)
3671     q = p
3672     p(0) = p(0) - 0.01#
3673     p(1) = p(1) - 0.015#
3674     q(0) = q(0) + 0.01#
3675     q(1) = q(1) + 0.015#
3676     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3677     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3679     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3680     EndEntity
3681     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3682     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3683     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3685     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3687     doc.SketchManager.InsertSketch True
3688     Set feature = NewestFeature()
3689     Remember "0", feature
3690     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3691     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3693     doc.ClearSelection2 True
3694     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3696     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3698     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3699     Remember "1", feature
3700     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
3701     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3703     doc.ClearSelection2 True
3704     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, False)
3705     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3706     Remember "2", feature
End Sub

Private Sub Build16()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3714     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3715     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3717     doc.ClearSelection2 True
3718     StartSketch "XY", Nothing, 0.0#
3719     p = LocalPoint(0.0#, 0.0#, 0.0#)
3720     q = p
3721     p(0) = p(0) - 0.01#
3722     p(1) = p(1) - 0.015#
3723     q(0) = q(0) + 0.01#
3724     q(1) = q(1) + 0.015#
3725     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3726     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3728     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3729     EndEntity
3730     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3731     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3732     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3734     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3736     doc.SketchManager.InsertSketch True
3737     Set feature = NewestFeature()
3738     Remember "0", feature
3739     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3740     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3742     doc.ClearSelection2 True
3743     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3745     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3747     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3748     Remember "1", feature
3749     apiInputs = "op=2 inputs(mm)={""angle"": 30, ""d1"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": true, ""kind"": ""chamfer"", ""mode"": ""distance_angle"", ""ref_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""type"": ""chamfer""}"
3750     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3752     doc.ClearSelection2 True
3753     Set feature = ChamferByReferenceFace(0.0#, 0.015#, 0.01#, 1, 0, 0, 0.0#, 0.0#, 0.01#, 0, 0, 1, 0.002#, 0.5235987755982988#, True)
3754     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3755     Remember "2", feature
End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3763     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3766     doc.ClearSelection2 True
3767     StartSketch "XY", Nothing, 0.0#
3768     p = LocalPoint(0.0#, 0.0#, 0.0#)
3769     q = p
3770     p(0) = p(0) - 0.01#
3771     p(1) = p(1) - 0.015#
3772     q(0) = q(0) + 0.01#
3773     q(1) = q(1) + 0.015#
3774     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3775     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3777     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3778     EndEntity
3779     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3780     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3781     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3783     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3785     doc.SketchManager.InsertSketch True
3786     Set feature = NewestFeature()
3787     Remember "0", feature
3788     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3791     doc.ClearSelection2 True
3792     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3794     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3796     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3797     Remember "1", feature
3798     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
3799     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3801     doc.ClearSelection2 True
3802     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
3804     doc.InsertFeatureShell 0.0015#, False
3805     Set feature = NewestFeature()
3806     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3808     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
3809     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3817     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3820     doc.ClearSelection2 True
3821     StartSketch "XY", Nothing, 0.0#
3822     p = LocalPoint(0.0#, 0.0#, 0.0#)
3823     q = p
3824     p(0) = p(0) - 0.01#
3825     p(1) = p(1) - 0.015#
3826     q(0) = q(0) + 0.01#
3827     q(1) = q(1) + 0.015#
3828     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3829     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3831     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3832     EndEntity
3833     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3834     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3835     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3837     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3839     doc.SketchManager.InsertSketch True
3840     Set feature = NewestFeature()
3841     Remember "0", feature
3842     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3845     doc.ClearSelection2 True
3846     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3848     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3850     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3851     Remember "1", feature
3852     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
3853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3855     doc.ClearSelection2 True
3856     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
3858     doc.InsertFeatureShell 0.002#, False
3859     Set feature = NewestFeature()
3860     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3862     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
3863     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
3874     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3875     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3877     doc.ClearSelection2 True
3878     StartSketch "XY", Nothing, 0.0#
3879     p = LocalPoint(0.0#, 0.0#, 0.0#)
3880     q = LocalPoint(0.06#, 0.04#, 0.0#)
3881     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3882     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3884     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3885     EndEntity
3886     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3887     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3888     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3890     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3892     doc.SketchManager.InsertSketch True
3893     Set feature = NewestFeature()
3894     Remember "0", feature
3895     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3896     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3898     doc.ClearSelection2 True
3899     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3901     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3903     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3904     Remember "1", feature
3905     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3906     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3908     doc.ClearSelection2 True
3909     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
3910     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3912     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3913     Remember "hole", feature
3914     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
3915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3917     doc.ClearSelection2 True
3918     Set axis1 = WorldAxis(1, 0, 0)
3919     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3921     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3923     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3925     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
3926     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3928     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
3930     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
3931     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
3942     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3945     doc.ClearSelection2 True
3946     StartSketch "XY", Nothing, 0.0#
3947     p = LocalPoint(0.0#, 0.0#, 0.0#)
3948     q = LocalPoint(0.06#, 0.04#, 0.0#)
3949     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3950     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3952     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3953     EndEntity
3954     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3955     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3956     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3958     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3960     doc.SketchManager.InsertSketch True
3961     Set feature = NewestFeature()
3962     Remember "0", feature
3963     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3964     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3966     doc.ClearSelection2 True
3967     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3969     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3971     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3972     Remember "1", feature
3973     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3976     doc.ClearSelection2 True
3977     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
3978     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3980     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3981     Remember "hole", feature
3982     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
3983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3985     doc.ClearSelection2 True
3986     Set axis1 = WorldAxis(1, 0, 0)
3987     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3991     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3993     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
3994     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3996     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
3998     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
3999     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
4008     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4009     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4011     doc.ClearSelection2 True
4012     StartSketch "XY", Nothing, 0.0#
4013     p = LocalPoint(0.0#, 0.0#, 0.0#)
4014     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
4015     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4017     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
4018     EndEntity
4019     Require segment, "Sketch entity creation failed"
4020     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4022     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4024     doc.SketchManager.InsertSketch True
4025     Set feature = NewestFeature()
4026     Remember "0", feature
4027     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4030     doc.ClearSelection2 True
4031     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4033     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4035     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4036     Remember "1", feature
4037     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4038     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4040     doc.ClearSelection2 True
4041     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
4042     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4044     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4045     Remember "hole", feature
4046     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
4047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4049     doc.ClearSelection2 True
4050     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4052     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4054     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
4055     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4057     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
4059     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
4060     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
4069     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4072     doc.ClearSelection2 True
4073     StartSketch "XY", Nothing, 0.0#
4074     p = LocalPoint(0.0#, 0.0#, 0.0#)
4075     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
4076     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4078     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
4079     EndEntity
4080     Require segment, "Sketch entity creation failed"
4081     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4083     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4085     doc.SketchManager.InsertSketch True
4086     Set feature = NewestFeature()
4087     Remember "0", feature
4088     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4091     doc.ClearSelection2 True
4092     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4094     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4096     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4097     Remember "1", feature
4098     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4099     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4101     doc.ClearSelection2 True
4102     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
4103     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4105     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4106     Remember "hole", feature
4107     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
4108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4110     doc.ClearSelection2 True
4111     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
4113     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4115     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
4116     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4118     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
4120     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
4121     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4129     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4130     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4132     doc.ClearSelection2 True
4133     StartSketch "XY", Nothing, 0.0#
4134     p = LocalPoint(0.0#, 0.0#, 0.0#)
4135     q = p
4136     p(0) = p(0) - 0.01#
4137     p(1) = p(1) - 0.015#
4138     q(0) = q(0) + 0.01#
4139     q(1) = q(1) + 0.015#
4140     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4141     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4143     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4144     EndEntity
4145     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4146     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4147     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4149     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4151     doc.SketchManager.InsertSketch True
4152     Set feature = NewestFeature()
4153     Remember "0", feature
4154     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4157     doc.ClearSelection2 True
4158     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4160     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4162     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4163     Remember "1", feature
4164     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
4165     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4167     doc.ClearSelection2 True
4168     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
4169     p = LocalPoint(0.0#, 0.015#, 0.005#)
4170     q = p
4171     p(0) = p(0) - 0.0025#
4172     p(1) = p(1) - 0.0025#
4173     q(0) = q(0) + 0.0025#
4174     q(1) = q(1) + 0.0025#
4175     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4176     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4178     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4179     EndEntity
4180     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4181     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4182     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4184     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4186     doc.SketchManager.InsertSketch True
4187     Set feature = NewestFeature()
4188     Remember "boss_profile", feature
4189     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
4190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4192     doc.ClearSelection2 True
4193     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4195     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4197     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
4198     Remember "boss", feature
4199     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
4200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4202     doc.ClearSelection2 True
4203     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
4205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4207     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
4208     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4210     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
4212     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
4213     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4221     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4222     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4224     doc.ClearSelection2 True
4225     StartSketch "XY", Nothing, 0.0#
4226     p = LocalPoint(0.0#, 0.0#, 0.0#)
4227     q = p
4228     p(0) = p(0) - 0.01#
4229     p(1) = p(1) - 0.015#
4230     q(0) = q(0) + 0.01#
4231     q(1) = q(1) + 0.015#
4232     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4233     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4235     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4236     EndEntity
4237     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4238     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4239     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4241     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4243     doc.SketchManager.InsertSketch True
4244     Set feature = NewestFeature()
4245     Remember "0", feature
4246     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4249     doc.ClearSelection2 True
4250     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4252     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4254     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4255     Remember "1", feature
4256     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
4257     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4259     doc.ClearSelection2 True
4260     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
4261     p = LocalPoint(0.0#, 0.015#, 0.005#)
4262     q = p
4263     p(0) = p(0) - 0.003#
4264     p(1) = p(1) - 0.0025#
4265     q(0) = q(0) + 0.003#
4266     q(1) = q(1) + 0.0025#
4267     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4268     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4270     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4271     EndEntity
4272     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4273     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4274     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4276     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4278     doc.SketchManager.InsertSketch True
4279     Set feature = NewestFeature()
4280     Remember "boss_profile", feature
4281     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
4282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4284     doc.ClearSelection2 True
4285     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4287     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4289     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
4290     Remember "boss", feature
4291     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
4292     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4294     doc.ClearSelection2 True
4295     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
4297     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4299     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
4300     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4302     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
4304     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
4305     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
4314     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
4315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4317     doc.ClearSelection2 True
4318     StartSketch "XY", Nothing, 0.0#
4319     p = LocalPoint(0.0#, 0.0#, 0.0#)
4320     q = LocalPoint(0.03#, 0.0#, 0.0#)
4321     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4322     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4324     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4325     EndEntity
4326     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4328     segment.ConstructionGeometry = False
4329     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4330     p = LocalPoint(0.03#, 0.0#, 0.0#)
4331     q = LocalPoint(0.04#, 0.01#, 0.0#)
4332     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
4333     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
4334     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
4336     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
4337     EndEntity
4338     Require segment, "Sketch entity creation failed"
4339     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
4340     p = LocalPoint(0.04#, 0.01#, 0.0#)
4341     q = LocalPoint(0.04#, 0.03#, 0.0#)
4342     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4343     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4345     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4346     EndEntity
4347     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4349     segment.ConstructionGeometry = False
4350     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4352     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4354     doc.SketchManager.InsertSketch True
4355     Set feature = NewestFeature()
4356     Remember "path", feature
4357     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
4358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4360     doc.ClearSelection2 True
4361     StartSketch "YZ", Nothing, 0.0#
4362     p = LocalPoint(0.0#, 0.0#, 0.0#)
4363     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
4364     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4366     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
4367     EndEntity
4368     Require segment, "Sketch entity creation failed"
4369     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4371     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4373     doc.SketchManager.InsertSketch True
4374     Set feature = NewestFeature()
4375     Remember "profile", feature
4376     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
4377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4379     doc.ClearSelection2 True
4380     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4382     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
4383     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4385     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4387     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
4388     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
4397     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
4398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4400     doc.ClearSelection2 True
4401     StartSketch "XY", Nothing, 0.0#
4402     p = LocalPoint(0.0#, 0.0#, 0.0#)
4403     q = LocalPoint(0.03#, 0.0#, 0.0#)
4404     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4405     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4407     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4408     EndEntity
4409     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4411     segment.ConstructionGeometry = False
4412     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4413     p = LocalPoint(0.03#, 0.0#, 0.0#)
4414     q = LocalPoint(0.04#, 0.01#, 0.0#)
4415     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
4416     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
4417     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
4419     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
4420     EndEntity
4421     Require segment, "Sketch entity creation failed"
4422     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
4423     p = LocalPoint(0.04#, 0.01#, 0.0#)
4424     q = LocalPoint(0.04#, 0.03#, 0.0#)
4425     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4426     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4428     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4429     EndEntity
4430     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4432     segment.ConstructionGeometry = False
4433     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4435     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4437     doc.SketchManager.InsertSketch True
4438     Set feature = NewestFeature()
4439     Remember "path", feature
4440     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
4441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4443     doc.ClearSelection2 True
4444     StartSketch "YZ", Nothing, 0.0#
4445     p = LocalPoint(0.0#, 0.0#, 0.0#)
4446     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
4447     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4449     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
4450     EndEntity
4451     Require segment, "Sketch entity creation failed"
4452     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4454     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4456     doc.SketchManager.InsertSketch True
4457     Set feature = NewestFeature()
4458     Remember "profile", feature
4459     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
4460     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4462     doc.ClearSelection2 True
4463     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4465     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
4466     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4468     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4470     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
4471     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4480     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
4481     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4483     doc.ClearSelection2 True
4484     StartSketch "XY", Nothing, 0.0#
4485     p = LocalPoint(0.0#, 0.0#, 0.0#)
4486     q = p
4487     p(0) = p(0) - 0.01#
4488     p(1) = p(1) - 0.01#
4489     q(0) = q(0) + 0.01#
4490     q(1) = q(1) + 0.01#
4491     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4492     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4494     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4495     EndEntity
4496     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4497     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4498     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4500     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4502     doc.SketchManager.InsertSketch True
4503     Set feature = NewestFeature()
4504     Remember "bottom", feature
4505     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
4506     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4508     doc.ClearSelection2 True
4509     StartSketch "XY", Nothing, 0.03#
4510     p = LocalPoint(0.0#, 0.0#, 0.03#)
4511     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4512     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4514     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4515     EndEntity
4516     Require segment, "Sketch entity creation failed"
4517     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4519     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4521     doc.SketchManager.InsertSketch True
4522     Set feature = NewestFeature()
4523     Remember "top", feature
4524     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
4525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4527     doc.ClearSelection2 True
4528     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4530     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
4531     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4533     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
4535     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
4536     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4545     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
4546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4548     doc.ClearSelection2 True
4549     StartSketch "XY", Nothing, 0.0#
4550     p = LocalPoint(0.0#, 0.0#, 0.0#)
4551     q = p
4552     p(0) = p(0) - 0.01#
4553     p(1) = p(1) - 0.01#
4554     q(0) = q(0) + 0.01#
4555     q(1) = q(1) + 0.01#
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
4569     Remember "bottom", feature
4570     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
4571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4573     doc.ClearSelection2 True
4574     StartSketch "XY", Nothing, 0.04#
4575     p = LocalPoint(0.0#, 0.0#, 0.04#)
4576     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4577     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4579     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4580     EndEntity
4581     Require segment, "Sketch entity creation failed"
4582     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4584     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4586     doc.SketchManager.InsertSketch True
4587     Set feature = NewestFeature()
4588     Remember "top", feature
4589     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
4590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4592     doc.ClearSelection2 True
4593     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4595     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
4596     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4598     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
4600     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
4601     Remember "2", feature
End Sub

Private Sub Build29()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
4610     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 20}, ""type"": ""app_specific""}"
4611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4613     doc.ClearSelection2 True
4614     AddEquation """plate_w"" = 20.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
4616     Set feature = doc.FirstFeature()
4617     Remember "0", feature
4618     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
4619     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4621     doc.ClearSelection2 True
4622     StartSketch "XY", Nothing, 0.0#
4623     p = LocalPoint(0.0#, 0.0#, 0.0#)
4624     q = p
4625     p(0) = p(0) - 0.01#
4626     p(1) = p(1) - 0.015#
4627     q(0) = q(0) + 0.01#
4628     q(1) = q(1) + 0.015#
4629     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4630     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4632     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4633     EndEntity
4634     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4635     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4636     Set widthDimension = lastDimension
4637     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4639     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4641     doc.SketchManager.InsertSketch True
4642     Set feature = NewestFeature()
4643     DriveDimension widthDimension, """plate_w""", 0.02#, "sketch width"
4644     Set widthDimension = Nothing
4645     Remember "1", feature
4646     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4649     doc.ClearSelection2 True
4650     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4652     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4654     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4655     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
4657     Set display = feature.GetFirstDisplayDimension()
4658     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
4660     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.01#, "extrude depth"
4661     Remember "2", feature
End Sub

Private Sub Build30()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim display As Object
4670     apiInputs = "op=0 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""parameter"", ""params"": {""name"": ""plate_w"", ""units"": ""mm"", ""value"": 25}, ""type"": ""app_specific""}"
4671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4673     doc.ClearSelection2 True
4674     AddEquation """plate_w"" = 25.0mm"
    stepLabel = currentIdentity & ": FirstFeature"
4676     Set feature = doc.FirstFeature()
4677     Remember "0", feature
4678     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 25}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch"", ""width_expression"": ""plate_w""}"
4679     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4681     doc.ClearSelection2 True
4682     StartSketch "XY", Nothing, 0.0#
4683     p = LocalPoint(0.0#, 0.0#, 0.0#)
4684     q = p
4685     p(0) = p(0) - 0.0125#
4686     p(1) = p(1) - 0.015#
4687     q(0) = q(0) + 0.0125#
4688     q(1) = q(1) + 0.015#
4689     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4690     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4692     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4693     EndEntity
4694     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4695     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4696     Set widthDimension = lastDimension
4697     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4701     doc.SketchManager.InsertSketch True
4702     Set feature = NewestFeature()
4703     DriveDimension widthDimension, """plate_w""", 0.025#, "sketch width"
4704     Set widthDimension = Nothing
4705     Remember "1", feature
4706     apiInputs = "op=2 inputs(mm)={""direction"": ""+"", ""distance"": 12.5, ""distance_expression"": ""plate_w/2"", ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4707     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4709     doc.ClearSelection2 True
4710     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4712     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4714     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.0125#, 0.0125#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4715     Require feature, "Extrude API returned no feature"
    stepLabel = currentIdentity & ": GetFirstDisplayDimension"
4717     Set display = feature.GetFirstDisplayDimension()
4718     Require display, "The extrude has no depth dimension to drive"
    stepLabel = currentIdentity & ": GetDimension2"
4720     DriveDimension display.GetDimension2(0), """plate_w""/2", 0.0125#, "extrude depth"
4721     Remember "2", feature
End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
4728     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
4729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4731     doc.ClearSelection2 True
4732     StartSketch "XY", Nothing, 0.015#
4733     p = LocalPoint(0.0#, 0.0#, 0.015#)
4734     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4735     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4737     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4738     EndEntity
4739     Require segment, "Sketch entity creation failed"
4740     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4742     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4744     doc.SketchManager.InsertSketch True
4745     Set feature = NewestFeature()
4746     Remember "0", feature
4747     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4748     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4750     doc.ClearSelection2 True
4751     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4753     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4755     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4756     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
4763     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
4764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4766     doc.ClearSelection2 True
4767     StartSketch "XY", Nothing, 0.02#
4768     p = LocalPoint(0.0#, 0.0#, 0.02#)
4769     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4770     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4772     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4773     EndEntity
4774     Require segment, "Sketch entity creation failed"
4775     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4777     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4779     doc.SketchManager.InsertSketch True
4780     Set feature = NewestFeature()
4781     Remember "0", feature
4782     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4785     doc.ClearSelection2 True
4786     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4788     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4790     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4791     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
4799     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
4800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4802     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4804     doc.SketchManager.Insert3DSketch True
4805     p = Array(0.0#, 0.0#, 0.0#)
4806     q = Array(0.02#, 0.0#, 0.0#)
4807     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4808     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4810     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4811     EndEntity
4812     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4814     segment.ConstructionGeometry = False
4815     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4816     p = Array(0.02#, 0.0#, 0.0#)
4817     q = Array(0.02#, 0.02#, 0.01#)
4818     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4819     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4821     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4822     EndEntity
4823     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4825     segment.ConstructionGeometry = False
4826     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4828     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4830     doc.SketchManager.Insert3DSketch True
4831     Set feature = NewestFeature()
4832     Remember "path", feature
4833     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
4834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4836     doc.ClearSelection2 True
4837     StartSketch "YZ", Nothing, 0.0#
4838     p = LocalPoint(0.0#, 0.0#, 0.0#)
4839     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
4840     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4842     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
4843     EndEntity
4844     Require segment, "Sketch entity creation failed"
4845     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4847     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4849     doc.SketchManager.InsertSketch True
4850     Set feature = NewestFeature()
4851     Remember "profile", feature
4852     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
4853     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4855     doc.ClearSelection2 True
4856     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4858     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
4859     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4861     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4863     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
4864     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
4872     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
4873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4875     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4877     doc.SketchManager.Insert3DSketch True
4878     p = Array(0.0#, 0.0#, 0.0#)
4879     q = Array(0.02#, 0.0#, 0.0#)
4880     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4881     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4883     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4884     EndEntity
4885     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4887     segment.ConstructionGeometry = False
4888     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4889     p = Array(0.02#, 0.0#, 0.0#)
4890     q = Array(0.02#, 0.02#, 0.015#)
4891     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4892     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4894     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4895     EndEntity
4896     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4898     segment.ConstructionGeometry = False
4899     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4901     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4903     doc.SketchManager.Insert3DSketch True
4904     Set feature = NewestFeature()
4905     Remember "path", feature
4906     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
4907     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4909     doc.ClearSelection2 True
4910     StartSketch "YZ", Nothing, 0.0#
4911     p = LocalPoint(0.0#, 0.0#, 0.0#)
4912     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
4913     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4915     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
4916     EndEntity
4917     Require segment, "Sketch entity creation failed"
4918     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4920     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4922     doc.SketchManager.InsertSketch True
4923     Set feature = NewestFeature()
4924     Remember "profile", feature
4925     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
4926     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4928     doc.ClearSelection2 True
4929     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4931     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
4932     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4934     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4936     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
4937     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4946     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4949     doc.ClearSelection2 True
4950     StartSketch "XY", Nothing, 0.0#
4951     p = LocalPoint(0.0#, 0.0#, 0.0#)
4952     q = p
4953     p(0) = p(0) - 0.01#
4954     p(1) = p(1) - 0.015#
4955     q(0) = q(0) + 0.01#
4956     q(1) = q(1) + 0.015#
4957     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4958     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4960     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4961     EndEntity
4962     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4963     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4964     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4966     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4968     doc.SketchManager.InsertSketch True
4969     Set feature = NewestFeature()
4970     Remember "0", feature
4971     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4972     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4974     doc.ClearSelection2 True
4975     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4977     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4979     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4980     Remember "1", feature
4981     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
4982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4984     doc.ClearSelection2 True
4985     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
4987     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
4989     doc.GraphicsRedraw2
4990     Set feature = lastFeature
4991     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5000     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5003     doc.ClearSelection2 True
5004     StartSketch "XY", Nothing, 0.0#
5005     p = LocalPoint(0.0#, 0.0#, 0.0#)
5006     q = p
5007     p(0) = p(0) - 0.01#
5008     p(1) = p(1) - 0.015#
5009     q(0) = q(0) + 0.01#
5010     q(1) = q(1) + 0.015#
5011     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5012     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5014     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5015     EndEntity
5016     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5017     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5018     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5020     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5022     doc.SketchManager.InsertSketch True
5023     Set feature = NewestFeature()
5024     Remember "0", feature
5025     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5026     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5028     doc.ClearSelection2 True
5029     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5031     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5033     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5034     Remember "1", feature
5035     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
5036     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5038     doc.ClearSelection2 True
5039     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
5041     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
5043     doc.GraphicsRedraw2
5044     Set feature = lastFeature
5045     Remember "2", feature
5046     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
5047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5049     doc.ClearSelection2 True
5050     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
5052     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
5054     doc.GraphicsRedraw2
5055     Set feature = lastFeature
5056     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
5063     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5066     doc.ClearSelection2 True
5067     StartSketch "XY", Nothing, 0.0#
5068     p = LocalPoint(0.0#, 0.0#, 0.0#)
5069     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
5070     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
5072     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
5073     EndEntity
5074     Require segment, "Sketch entity creation failed"
5075     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
5077     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5079     doc.SketchManager.InsertSketch True
5080     Set feature = NewestFeature()
5081     Remember "0", feature
5082     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
5083     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5085     doc.ClearSelection2 True
5086     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5088     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
5090     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
5091     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5099     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5102     doc.ClearSelection2 True
5103     StartSketch "XY", Nothing, 0.0#
5104     p = LocalPoint(0.0#, 0.0#, 0.0#)
5105     q = LocalPoint(0.1#, 0.06#, 0.0#)
5106     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5107     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5109     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5110     EndEntity
5111     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5112     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5113     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5115     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5117     doc.SketchManager.InsertSketch True
5118     Set feature = NewestFeature()
5119     Remember "0", feature
5120     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5123     doc.ClearSelection2 True
5124     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5125     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5133     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5134     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5136     doc.ClearSelection2 True
5137     StartSketch "XY", Nothing, 0.0#
5138     p = LocalPoint(0.0#, 0.0#, 0.0#)
5139     q = LocalPoint(0.1#, 0.06#, 0.0#)
5140     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5141     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5143     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5144     EndEntity
5145     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5146     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5147     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5149     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5151     doc.SketchManager.InsertSketch True
5152     Set feature = NewestFeature()
5153     Remember "0", feature
5154     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5157     doc.ClearSelection2 True
5158     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
5159     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5168     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5169     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5171     doc.ClearSelection2 True
5172     StartSketch "XY", Nothing, 0.0#
5173     p = LocalPoint(0.0#, 0.0#, 0.0#)
5174     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
5189     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5190     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5192     doc.ClearSelection2 True
5193     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5194     Remember "1", feature
5195     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5196     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5198     doc.ClearSelection2 True
5199     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5200     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5201     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5210     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5211     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5213     doc.ClearSelection2 True
5214     StartSketch "XY", Nothing, 0.0#
5215     p = LocalPoint(0.0#, 0.0#, 0.0#)
5216     q = LocalPoint(0.1#, 0.06#, 0.0#)
5217     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5218     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5220     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5221     EndEntity
5222     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5223     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5224     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5226     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5228     doc.SketchManager.InsertSketch True
5229     Set feature = NewestFeature()
5230     Remember "0", feature
5231     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5232     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5234     doc.ClearSelection2 True
5235     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5236     Remember "1", feature
5237     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5240     doc.ClearSelection2 True
5241     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5242     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5243     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5252     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5253     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5255     doc.ClearSelection2 True
5256     StartSketch "XY", Nothing, 0.0#
5257     p = LocalPoint(0.0#, 0.0#, 0.0#)
5258     q = LocalPoint(0.1#, 0.06#, 0.0#)
5259     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5260     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5262     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5263     EndEntity
5264     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5265     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5266     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5268     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5270     doc.SketchManager.InsertSketch True
5271     Set feature = NewestFeature()
5272     Remember "0", feature
5273     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5276     doc.ClearSelection2 True
5277     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5278     Remember "1", feature
5279     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5280     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5282     doc.ClearSelection2 True
5283     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5284     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5285     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5294     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5297     doc.ClearSelection2 True
5298     StartSketch "XY", Nothing, 0.0#
5299     p = LocalPoint(0.0#, 0.0#, 0.0#)
5300     q = LocalPoint(0.1#, 0.06#, 0.0#)
5301     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5302     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5304     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5305     EndEntity
5306     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5307     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5308     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5310     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5312     doc.SketchManager.InsertSketch True
5313     Set feature = NewestFeature()
5314     Remember "0", feature
5315     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5318     doc.ClearSelection2 True
5319     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5320     Remember "1", feature
5321     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5322     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5324     doc.ClearSelection2 True
5325     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5326     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5327     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5336     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5339     doc.ClearSelection2 True
5340     StartSketch "XY", Nothing, 0.0#
5341     p = LocalPoint(0.0#, 0.0#, 0.0#)
5342     q = LocalPoint(0.1#, 0.06#, 0.0#)
5343     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5344     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5346     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5347     EndEntity
5348     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5349     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5350     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5352     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5354     doc.SketchManager.InsertSketch True
5355     Set feature = NewestFeature()
5356     Remember "0", feature
5357     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5358     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5360     doc.ClearSelection2 True
5361     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5362     Remember "1", feature
5363     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5364     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5366     doc.ClearSelection2 True
5367     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5368     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
5369     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
5379     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5380     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5382     doc.ClearSelection2 True
5383     StartSketch "XY", Nothing, 0.0#
5384     p = LocalPoint(0.0#, 0.0#, 0.0#)
5385     q = LocalPoint(0.1#, 0.06#, 0.0#)
5386     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5387     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5389     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5390     EndEntity
5391     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5392     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5393     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5395     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5397     doc.SketchManager.InsertSketch True
5398     Set feature = NewestFeature()
5399     Remember "0", feature
5400     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5403     doc.ClearSelection2 True
5404     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5405     Remember "1", feature
5406     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5409     doc.ClearSelection2 True
5410     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5411     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
5412     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5413     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
5423     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5426     doc.ClearSelection2 True
5427     StartSketch "XY", Nothing, 0.0#
5428     p = LocalPoint(0.0#, 0.0#, 0.0#)
5429     q = LocalPoint(0.1#, 0.06#, 0.0#)
5430     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5431     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5433     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5434     EndEntity
5435     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5436     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5437     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5439     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5441     doc.SketchManager.InsertSketch True
5442     Set feature = NewestFeature()
5443     Remember "0", feature
5444     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5445     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5447     doc.ClearSelection2 True
5448     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5449     Remember "1", feature
5450     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5451     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5453     doc.ClearSelection2 True
5454     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5455     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
5456     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5457     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5466     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5469     doc.ClearSelection2 True
5470     StartSketch "XY", Nothing, 0.0#
5471     p = LocalPoint(0.0#, 0.0#, 0.0#)
5472     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
5487     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5488     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5490     doc.ClearSelection2 True
5491     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5492     Remember "1", feature
5493     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5496     doc.ClearSelection2 True
5497     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5498     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
5499     Remember "2", feature
End Sub

Private Sub Build48()

End Sub

Private Sub Build49()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5512     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5513     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5515     doc.ClearSelection2 True
5516     StartSketch "XY", Nothing, 0.0#
5517     p = LocalPoint(0.0#, 0.0#, 0.0#)
5518     q = LocalPoint(0.1#, 0.06#, 0.0#)
5519     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5520     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5522     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5523     EndEntity
5524     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5525     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5526     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5528     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5530     doc.SketchManager.InsertSketch True
5531     Set feature = NewestFeature()
5532     Remember "0", feature
5533     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5536     doc.ClearSelection2 True
5537     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5538     Remember "1", feature
5539     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5542     doc.ClearSelection2 True
5543     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
5544     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5545     Set flangeEdges(0) = segment
5546     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5547     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
5548     Set flangeEdges(1) = segment
5549     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5550     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
5551     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
5552     Remember "2", feature
End Sub

Private Sub Build50()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5561     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5564     doc.ClearSelection2 True
5565     StartSketch "XY", Nothing, 0.0#
5566     p = LocalPoint(0.0#, 0.0#, 0.0#)
5567     q = LocalPoint(0.1#, 0.06#, 0.0#)
5568     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5569     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5571     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5572     EndEntity
5573     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5574     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5575     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5577     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5579     doc.SketchManager.InsertSketch True
5580     Set feature = NewestFeature()
5581     Remember "0", feature
5582     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5583     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5585     doc.ClearSelection2 True
5586     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5587     Remember "1", feature
5588     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""square"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5591     doc.ClearSelection2 True
5592     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
5593     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5594     Set flangeEdges(0) = segment
5595     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5596     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
5597     Set flangeEdges(1) = segment
5598     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5599     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
5600     Set feature = CornerReliefFeature(1, 0.004#, "square", 0.0005#)
5601     Remember "2", feature
End Sub

Private Sub Build51()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5610     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5613     doc.ClearSelection2 True
5614     StartSketch "XY", Nothing, 0.0#
5615     p = LocalPoint(0.0#, 0.0#, 0.0#)
5616     q = LocalPoint(0.1#, 0.06#, 0.0#)
5617     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5618     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5620     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5621     EndEntity
5622     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5623     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5624     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5626     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5628     doc.SketchManager.InsertSketch True
5629     Set feature = NewestFeature()
5630     Remember "0", feature
5631     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5634     doc.ClearSelection2 True
5635     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5636     Remember "1", feature
5637     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""tear"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5638     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5640     doc.ClearSelection2 True
5641     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
5642     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5643     Set flangeEdges(0) = segment
5644     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5645     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
5646     Set flangeEdges(1) = segment
5647     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5648     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
5649     Set feature = CornerReliefFeature(3, 0.004#, "tear", 0.0005#)
5650     Remember "2", feature
End Sub

Private Sub Build52()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5659     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5660     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5662     doc.ClearSelection2 True
5663     StartSketch "XY", Nothing, 0.0#
5664     p = LocalPoint(0.0#, 0.0#, 0.0#)
5665     q = LocalPoint(0.1#, 0.06#, 0.0#)
5666     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5667     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5669     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5670     EndEntity
5671     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5672     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5673     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5675     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5677     doc.SketchManager.InsertSketch True
5678     Set feature = NewestFeature()
5679     Remember "0", feature
5680     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5683     doc.ClearSelection2 True
5684     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5685     Remember "1", feature
5686     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 5, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5689     doc.ClearSelection2 True
5690     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
5691     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5692     Set flangeEdges(0) = segment
5693     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5694     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
5695     Set flangeEdges(1) = segment
5696     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5697     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
5698     Set feature = CornerReliefFeature(0, 0.005#, "round", 0.0005#)
5699     Remember "2", feature
End Sub

Private Sub Build53()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5708     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5711     doc.ClearSelection2 True
5712     StartSketch "XY", Nothing, 0.0#
5713     p = LocalPoint(0.0#, 0.0#, 0.0#)
5714     q = LocalPoint(0.1#, 0.06#, 0.0#)
5715     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5716     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5718     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5719     EndEntity
5720     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5721     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5722     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5724     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5726     doc.SketchManager.InsertSketch True
5727     Set feature = NewestFeature()
5728     Remember "0", feature
5729     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5732     doc.ClearSelection2 True
5733     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5734     Remember "1", feature
5735     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.8, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5736     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5738     doc.ClearSelection2 True
5739     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
5740     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5741     Set flangeEdges(0) = segment
5742     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5743     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
5744     Set flangeEdges(1) = segment
5745     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5746     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0008#)
5747     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0008#)
5748     Remember "2", feature
End Sub

Private Sub Build54()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5757     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5760     doc.ClearSelection2 True
5761     StartSketch "XY", Nothing, 0.0#
5762     p = LocalPoint(0.0#, 0.0#, 0.0#)
5763     q = LocalPoint(0.1#, 0.06#, 0.0#)
5764     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5765     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5767     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5768     EndEntity
5769     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5770     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5771     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5773     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5775     doc.SketchManager.InsertSketch True
5776     Set feature = NewestFeature()
5777     Remember "0", feature
5778     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5781     doc.ClearSelection2 True
5782     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5783     Remember "1", feature
5784     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5785     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5787     doc.ClearSelection2 True
5788     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
5789     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5790     Set flangeEdges(0) = segment
5791     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5792     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
5793     Set flangeEdges(1) = segment
5794     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
5795     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#, 0.0005#)
5796     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
5797     Remember "2", feature
End Sub

Private Sub Build55()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5806     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5809     doc.ClearSelection2 True
5810     StartSketch "XY", Nothing, 0.0#
5811     p = LocalPoint(0.0#, 0.0#, 0.0#)
5812     q = LocalPoint(0.1#, 0.06#, 0.0#)
5813     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5814     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5816     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5817     EndEntity
5818     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5819     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5820     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5822     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5824     doc.SketchManager.InsertSketch True
5825     Set feature = NewestFeature()
5826     Remember "0", feature
5827     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5828     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5830     doc.ClearSelection2 True
5831     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5832     Remember "1", feature
5833     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5836     doc.ClearSelection2 True
5837     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5838     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5839     Remember "2", feature
5840     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5841     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5843     doc.ClearSelection2 True
5844     p = Array(0.05#, 0.06#, 0.022#)
5845     p(2) = FlangeTop(p(2), 2, 1)
5846     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1)
5847     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5856     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5857     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5859     doc.ClearSelection2 True
5860     StartSketch "XY", Nothing, 0.0#
5861     p = LocalPoint(0.0#, 0.0#, 0.0#)
5862     q = LocalPoint(0.1#, 0.06#, 0.0#)
5863     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5864     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5866     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5867     EndEntity
5868     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5869     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5870     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5872     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5874     doc.SketchManager.InsertSketch True
5875     Set feature = NewestFeature()
5876     Remember "0", feature
5877     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5878     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5880     doc.ClearSelection2 True
5881     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5882     Remember "1", feature
5883     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5884     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5886     doc.ClearSelection2 True
5887     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5888     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5889     Remember "2", feature
5890     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5891     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5893     doc.ClearSelection2 True
5894     p = Array(0.05#, 0.06#, 0.022#)
5895     p(2) = FlangeTop(p(2), 2, 1)
5896     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1)
5897     Remember "3", feature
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
5918     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5921     doc.ClearSelection2 True
5922     StartSketch "XY", Nothing, 0.0#
5923     p = LocalPoint(0.0#, 0.0#, 0.0#)
5924     q = LocalPoint(0.1#, 0.06#, 0.0#)
5925     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5926     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5928     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5929     EndEntity
5930     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5931     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5932     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5934     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5936     doc.SketchManager.InsertSketch True
5937     Set feature = NewestFeature()
5938     Remember "0", feature
5939     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5940     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5942     doc.ClearSelection2 True
5943     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5944     Remember "1", feature
5945     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5948     doc.ClearSelection2 True
5949     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5950     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5951     Remember "2", feature
5952     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5955     doc.ClearSelection2 True
5956     p = Array(0.05#, 0.06#, 0.022#)
5957     p(2) = FlangeTop(p(2), 2, 1)
5958     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1)
5959     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5968     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5971     doc.ClearSelection2 True
5972     StartSketch "XY", Nothing, 0.0#
5973     p = LocalPoint(0.0#, 0.0#, 0.0#)
5974     q = LocalPoint(0.1#, 0.06#, 0.0#)
5975     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5976     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5978     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5979     EndEntity
5980     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5981     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5982     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5984     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5986     doc.SketchManager.InsertSketch True
5987     Set feature = NewestFeature()
5988     Remember "0", feature
5989     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5990     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5992     doc.ClearSelection2 True
5993     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5994     Remember "1", feature
5995     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5998     doc.ClearSelection2 True
5999     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6000     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
6001     Remember "2", feature
6002     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6003     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6005     doc.ClearSelection2 True
6006     p = Array(0.05#, 0.06#, 0.022#)
6007     p(2) = FlangeTop(p(2), 2, 1)
6008     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1)
6009     Remember "3", feature
End Sub

Private Sub Build62()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6018     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6019     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6021     doc.ClearSelection2 True
6022     StartSketch "XY", Nothing, 0.0#
6023     p = LocalPoint(0.0#, 0.0#, 0.0#)
6024     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
6038     Remember "0", feature
6039     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6042     doc.ClearSelection2 True
6043     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6044     Remember "1", feature
6045     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_radius"": 1, ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}, {""edge"": {""dir"": ""Y"", ""through"": [100, 30, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6048     doc.ClearSelection2 True
6049     If swMajor < 30 Then Err.Raise 5, , "Several-edge flange needs SolidWorks 2022 (revision 30): this is revision " & CStr(swMajor)
6050     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6051     Set flangeEdges(0) = segment
6052     Set flangeSketches(0) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6053     Set segment = Geom("edge", 0.1#, 0.03#, 0.002#, 0, 1, 0)
6054     Set flangeEdges(1) = segment
6055     Set flangeSketches(1) = FlangeProfile(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty)
6056     Set feature = FlangeFeature(2, 1.5707963267948966#, 0.02#, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#, 0.0005#)
6057     Set feature = CornerReliefFeature(0, 0.004#, "round", 0.0005#)
6058     Remember "2", feature
6059     apiInputs = "op=3 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6060     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6062     doc.ClearSelection2 True
6063     Set feature = FoldedFlatPattern()
6064     Remember "3", feature
End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6073     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6076     doc.ClearSelection2 True
6077     StartSketch "XY", Nothing, 0.0#
6078     p = LocalPoint(0.0#, 0.0#, 0.0#)
6079     q = LocalPoint(0.1#, 0.06#, 0.0#)
6080     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6081     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6083     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6084     EndEntity
6085     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6086     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6087     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6089     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6091     doc.SketchManager.InsertSketch True
6092     Set feature = NewestFeature()
6093     Remember "0", feature
6094     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6097     doc.ClearSelection2 True
6098     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6099     Remember "1", feature
6100     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6101     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6103     doc.ClearSelection2 True
6104     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6105     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
6106     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6115     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6116     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6118     doc.ClearSelection2 True
6119     StartSketch "XY", Nothing, 0.0#
6120     p = LocalPoint(0.0#, 0.0#, 0.0#)
6121     q = LocalPoint(0.1#, 0.06#, 0.0#)
6122     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6123     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6125     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6126     EndEntity
6127     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6128     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6129     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6131     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6133     doc.SketchManager.InsertSketch True
6134     Set feature = NewestFeature()
6135     Remember "0", feature
6136     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6137     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6139     doc.ClearSelection2 True
6140     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6141     Remember "1", feature
6142     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6145     doc.ClearSelection2 True
6146     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6147     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
6148     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6157     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6160     doc.ClearSelection2 True
6161     StartSketch "XY", Nothing, 0.0#
6162     p = LocalPoint(0.0#, 0.0#, 0.0#)
6163     q = LocalPoint(0.1#, 0.06#, 0.0#)
6164     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6165     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6167     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6168     EndEntity
6169     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6170     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6171     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6173     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6175     doc.SketchManager.InsertSketch True
6176     Set feature = NewestFeature()
6177     Remember "0", feature
6178     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6181     doc.ClearSelection2 True
6182     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6183     Remember "1", feature
6184     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6185     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6187     doc.ClearSelection2 True
6188     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6189     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
6190     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6199     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6200     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6202     doc.ClearSelection2 True
6203     StartSketch "XY", Nothing, 0.0#
6204     p = LocalPoint(0.0#, 0.0#, 0.0#)
6205     q = LocalPoint(0.1#, 0.06#, 0.0#)
6206     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6207     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6209     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6210     EndEntity
6211     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6212     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6213     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6215     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6217     doc.SketchManager.InsertSketch True
6218     Set feature = NewestFeature()
6219     Remember "0", feature
6220     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6223     doc.ClearSelection2 True
6224     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6225     Remember "1", feature
6226     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6227     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6229     doc.ClearSelection2 True
6230     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
6231     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
6232     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6240     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6241     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6243     doc.ClearSelection2 True
6244     StartSketch "XY", Nothing, 0.0#
6245     p = LocalPoint(0.0#, 0.0#, 0.0#)
6246     q = LocalPoint(0.1#, 0.06#, 0.0#)
6247     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6248     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6250     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6251     EndEntity
6252     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6253     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6254     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6256     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6258     doc.SketchManager.InsertSketch True
6259     Set feature = NewestFeature()
6260     Remember "0", feature
6261     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6264     doc.ClearSelection2 True
6265     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6266     Remember "1", feature
6267     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6270     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6272     doc.ClearSelection2 True
6273     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
6274     Set feature = BreakCornerFeature(0.003#)
6275     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6283     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6284     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6286     doc.ClearSelection2 True
6287     StartSketch "XY", Nothing, 0.0#
6288     p = LocalPoint(0.0#, 0.0#, 0.0#)
6289     q = LocalPoint(0.1#, 0.06#, 0.0#)
6290     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6291     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6293     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6294     EndEntity
6295     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6296     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6297     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6299     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6301     doc.SketchManager.InsertSketch True
6302     Set feature = NewestFeature()
6303     Remember "0", feature
6304     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6307     doc.ClearSelection2 True
6308     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6309     Remember "1", feature
6310     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6311     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6313     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6315     doc.ClearSelection2 True
6316     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
6317     Set feature = BreakCornerFeature(0.005#)
6318     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
6326     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6327     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6329     doc.ClearSelection2 True
6330     StartSketch "XY", Nothing, 0.0#
6331     p = LocalPoint(0.0#, 0.0#, 0.0#)
6332     q = LocalPoint(0.1#, 0.06#, 0.0#)
6333     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6334     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6336     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6337     EndEntity
6338     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6339     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6340     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6342     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6344     doc.SketchManager.InsertSketch True
6345     Set feature = NewestFeature()
6346     Remember "0", feature
6347     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6348     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6350     doc.ClearSelection2 True
6351     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6352     Remember "1", feature
6353     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6354     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6356     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6358     doc.ClearSelection2 True
6359     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
6360     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
6361     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
6362     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
6363     Set feature = BreakCornerFeature(0.003#)
6364     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6373     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6374     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6376     doc.ClearSelection2 True
6377     StartSketch "XY", Nothing, 0.0#
6378     p = LocalPoint(0.0#, 0.0#, 0.0#)
6379     q = LocalPoint(0.1#, 0.06#, 0.0#)
6380     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6381     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6383     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6384     EndEntity
6385     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6386     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6387     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6389     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6391     doc.SketchManager.InsertSketch True
6392     Set feature = NewestFeature()
6393     Remember "0", feature
6394     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6397     doc.ClearSelection2 True
6398     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6399     Remember "1", feature
6400     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6401     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6403     doc.ClearSelection2 True
6404     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
6405     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6407     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6408     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6419     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6422     doc.ClearSelection2 True
6423     StartSketch "XY", Nothing, 0.0#
6424     p = LocalPoint(0.0#, 0.0#, 0.0#)
6425     q = LocalPoint(0.1#, 0.06#, 0.0#)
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
6440     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6443     doc.ClearSelection2 True
6444     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6445     Remember "1", feature
6446     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6449     doc.ClearSelection2 True
6450     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
6451     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6453     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6454     Remember "hole", feature
6455     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
6456     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6458     doc.ClearSelection2 True
6459     Set axis1 = WorldAxis(1, 0, 0)
6460     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6462     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6464     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6466     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6467     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6469     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6471     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
6472     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6483     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6484     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6486     doc.ClearSelection2 True
6487     StartSketch "XY", Nothing, 0.0#
6488     p = LocalPoint(0.0#, 0.0#, 0.0#)
6489     q = LocalPoint(0.1#, 0.06#, 0.0#)
6490     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6491     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6493     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6494     EndEntity
6495     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6496     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6497     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6499     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6501     doc.SketchManager.InsertSketch True
6502     Set feature = NewestFeature()
6503     Remember "0", feature
6504     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6505     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6507     doc.ClearSelection2 True
6508     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6509     Remember "1", feature
6510     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6513     doc.ClearSelection2 True
6514     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
6515     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6517     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6518     Remember "hole", feature
6519     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
6520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6522     doc.ClearSelection2 True
6523     Set axis1 = WorldAxis(1, 0, 0)
6524     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6526     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6528     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6530     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6531     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6533     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6535     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
6536     Remember "pattern", feature
6537     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
6538     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6540     doc.ClearSelection2 True
6541     Set feature = ReferencePlane("YZ", 0.05#)
6542     Remember "4", feature
6543     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
6544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6546     doc.ClearSelection2 True
6547     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
6549     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6551     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6552     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6554     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
6555     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6557     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6559     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6560     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
6571     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
6572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6574     doc.ClearSelection2 True
6575     StartSketch "XY", Nothing, 0.0#
6576     p = LocalPoint(0.0#, 0.0#, 0.0#)
6577     q = LocalPoint(0.1#, 0.06#, 0.0#)
6578     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6579     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
6581     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
6582     EndEntity
6583     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
6584     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
6585     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
6587     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6589     doc.SketchManager.InsertSketch True
6590     Set feature = NewestFeature()
6591     Remember "0", feature
6592     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6595     doc.ClearSelection2 True
6596     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
6597     Remember "1", feature
6598     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6599     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6601     doc.ClearSelection2 True
6602     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
6603     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6605     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6606     Remember "hole", feature
6607     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
6608     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6610     doc.ClearSelection2 True
6611     Set axis1 = WorldAxis(1, 0, 0)
6612     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6614     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6616     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6618     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
6619     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6621     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6623     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
6624     Remember "pattern", feature
6625     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
6626     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6628     doc.ClearSelection2 True
6629     Set feature = ReferencePlane("YZ", 0.05#)
6630     Remember "4", feature
6631     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
6632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6634     doc.ClearSelection2 True
6635     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
6637     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6639     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
6640     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6642     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
6643     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6645     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
6647     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
6648     Remember "5", feature
6649     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
6650     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6652     doc.ClearSelection2 True
6653     Set feature = FoldedFlatPattern()
6654     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
6660     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6663     doc.ClearSelection2 True
6664     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6665     Set feature = InsertComponent("P01a", "block", transform, True)
6666     Remember "0", feature
6667     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6670     doc.ClearSelection2 True
6671     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6672     Set feature = InsertComponent("P02a", "ring", transform, False)
6673     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
6679     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6682     doc.ClearSelection2 True
6683     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6684     Set feature = InsertComponent("P01a", "block", transform, True)
6685     Remember "0", feature
6686     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6687     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6689     doc.ClearSelection2 True
6690     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6691     Set feature = InsertComponent("P02a", "ring", transform, False)
6692     Remember "1", feature
6693     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
6694     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6696     doc.ClearSelection2 True
6697     Set feature = components("block")
6698     Ground feature, False
6699     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
6705     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6708     doc.ClearSelection2 True
6709     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6710     Set feature = InsertComponent("P01a", "block", transform, True)
6711     Remember "0", feature
6712     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6713     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6715     doc.ClearSelection2 True
6716     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6717     Set feature = InsertComponent("P02a", "ring", transform, False)
6718     Remember "1", feature
6719     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
6720     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6722     doc.ClearSelection2 True
6723     Set feature = components("ring")
6724     Ground feature, True
6725     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
6731     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6734     doc.ClearSelection2 True
6735     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6736     Set feature = InsertComponent("P01a", "block", transform, True)
6737     Remember "0", feature
6738     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6739     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6741     doc.ClearSelection2 True
6742     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6743     Set feature = InsertComponent("P02a", "ring", transform, False)
6744     Remember "1", feature
6745     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
6746     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6748     doc.ClearSelection2 True
6749     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
6751     feature.Visible = 0
6752     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
6758     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6759     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6761     doc.ClearSelection2 True
6762     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6763     Set feature = InsertComponent("P01a", "block", transform, True)
6764     Remember "0", feature
6765     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6768     doc.ClearSelection2 True
6769     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6770     Set feature = InsertComponent("P02a", "ring", transform, False)
6771     Remember "1", feature
6772     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
6773     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6775     doc.ClearSelection2 True
6776     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
6778     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
6779     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
6785     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6788     doc.ClearSelection2 True
6789     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6790     Set feature = InsertComponent("P01a", "block", transform, True)
6791     Remember "0", feature
6792     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6795     doc.ClearSelection2 True
6796     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6797     Set feature = InsertComponent("P02a", "ring", transform, False)
6798     Remember "1", feature
6799     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6800     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6802     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6804     doc.ClearSelection2 True
6805     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
6806     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
6807     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
6808     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
6814     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6817     doc.ClearSelection2 True
6818     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6819     Set feature = InsertComponent("P01a", "block", transform, True)
6820     Remember "0", feature
6821     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6824     doc.ClearSelection2 True
6825     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6826     Set feature = InsertComponent("P02a", "ring", transform, False)
6827     Remember "1", feature
6828     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6831     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6833     doc.ClearSelection2 True
6834     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
6835     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
6836     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
6837     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
6843     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6846     doc.ClearSelection2 True
6847     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6848     Set feature = InsertComponent("P01a", "block", transform, True)
6849     Remember "0", feature
6850     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6851     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6853     doc.ClearSelection2 True
6854     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6855     Set feature = InsertComponent("P02a", "ring", transform, False)
6856     Remember "1", feature
6857     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6858     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6860     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6862     doc.ClearSelection2 True
6863     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
6864     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
6865     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
6866     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
6872     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6875     doc.ClearSelection2 True
6876     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6877     Set feature = InsertComponent("P01a", "block", transform, True)
6878     Remember "0", feature
6879     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6880     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6882     doc.ClearSelection2 True
6883     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6884     Set feature = InsertComponent("P02a", "ring", transform, False)
6885     Remember "1", feature
6886     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6887     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6889     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6891     doc.ClearSelection2 True
6892     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
6893     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
6894     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
6895     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
6901     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6904     doc.ClearSelection2 True
6905     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6906     Set feature = InsertComponent("P01a", "block", transform, True)
6907     Remember "0", feature
6908     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6909     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6911     doc.ClearSelection2 True
6912     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6913     Set feature = InsertComponent("P02a", "ring", transform, False)
6914     Remember "1", feature
6915     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6916     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6918     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6920     doc.ClearSelection2 True
6921     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
6922     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
6923     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
6924     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
6930     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6933     doc.ClearSelection2 True
6934     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6935     Set feature = InsertComponent("P01a", "block", transform, True)
6936     Remember "0", feature
6937     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6938     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6940     doc.ClearSelection2 True
6941     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6942     Set feature = InsertComponent("P02a", "ring", transform, False)
6943     Remember "1", feature
6944     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6945     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6947     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6949     doc.ClearSelection2 True
6950     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
6951     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
6952     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
6953     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
6959     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6962     doc.ClearSelection2 True
6963     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6964     Set feature = InsertComponent("P03a", "P03a", transform, True)
6965     Remember "0", feature
6966     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6967     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6969     doc.ClearSelection2 True
6970     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6971     Set feature = InsertComponent("P16a", "P16a", transform, False)
6972     Remember "1", feature
6973     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6974     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6976     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6978     doc.ClearSelection2 True
6979     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
6980     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
6981     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6983     doc.ClearSelection2 True
6984     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
6985     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
6986     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
6987     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
6993     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6994     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6996     doc.ClearSelection2 True
6997     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6998     Set feature = InsertComponent("P03a", "P03a", transform, True)
6999     Remember "0", feature
7000     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7001     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7003     doc.ClearSelection2 True
7004     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7005     Set feature = InsertComponent("P16a", "P16a", transform, False)
7006     Remember "1", feature
7007     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7010     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
7012     doc.ClearSelection2 True
7013     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
7014     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
7015     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7017     doc.ClearSelection2 True
7018     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
7019     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
7020     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
7021     Remember "2", feature
End Sub

Private Sub Build87()

End Sub

Private Sub Build88()

End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
7038     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7039     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7041     doc.ClearSelection2 True
7042     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7043     Set feature = InsertComponent("P01a", "block", transform, True)
7044     Remember "0", feature
7045     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7048     doc.ClearSelection2 True
7049     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7050     Set feature = InsertComponent("P02a", "ring", transform, False)
7051     Remember "1", feature
7052     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
7053     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7055     doc.ClearSelection2 True
7056     Set axis1 = WorldAxis(1, 0, 0)
7057     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7059     doc.ClearSelection2 True
7060     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
7062     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
7064     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
7066     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7068     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7070     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7072     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
7073     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
7082     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7083     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7085     doc.ClearSelection2 True
7086     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7087     Set feature = InsertComponent("P01a", "block", transform, True)
7088     Remember "0", feature
7089     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7090     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7092     doc.ClearSelection2 True
7093     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7094     Set feature = InsertComponent("P02a", "ring", transform, False)
7095     Remember "1", feature
7096     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
7097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7099     doc.ClearSelection2 True
7100     Set axis1 = WorldAxis(1, 0, 0)
7101     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
7103     doc.ClearSelection2 True
7104     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
7106     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
7108     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
7110     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7112     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7114     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
7116     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
7117     Remember "2", feature
End Sub

Private Sub Build91()

End Sub

Private Sub Build92()

End Sub

Private Sub Build93()

End Sub

Private Sub Build94()

End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
7140     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7141     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7143     doc.ClearSelection2 True
7144     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7145     Set feature = InsertComponent("P01a", "block", transform, True)
7146     Remember "0", feature
7147     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7150     doc.ClearSelection2 True
7151     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7152     Set feature = InsertComponent("P02a", "ring", transform, False)
7153     Remember "1", feature
7154     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
7155     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7157     doc.ClearSelection2 True
7158     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7160     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7162     doc.GraphicsRedraw2
7163     Set feature = lastFeature
7164     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
7171     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7172     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7174     doc.ClearSelection2 True
7175     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
7176     Set feature = InsertComponent("P01a", "block", transform, True)
7177     Remember "0", feature
7178     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
7179     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7181     doc.ClearSelection2 True
7182     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
7183     Set feature = InsertComponent("P02a", "ring", transform, False)
7184     Remember "1", feature
7185     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
7186     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7188     doc.ClearSelection2 True
7189     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
7191     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
7193     doc.GraphicsRedraw2
7194     Set feature = lastFeature
7195     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
7204     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
7205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7207     doc.ClearSelection2 True
7208     StartSketch "XZ", Nothing, 0.0#
7209     p = LocalPoint(0.0#, 0.0#, 0.0#)
7210     q = LocalPoint(0.04#, 0.0#, 0.0#)
7211     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7212     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7214     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7215     EndEntity
7216     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7218     segment.ConstructionGeometry = False
7219     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7220     p = LocalPoint(0.04#, 0.0#, 0.0#)
7221     q = LocalPoint(0.04#, 0.0#, 0.005#)
7222     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7223     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7225     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7226     EndEntity
7227     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7229     segment.ConstructionGeometry = False
7230     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7231     p = LocalPoint(0.04#, 0.0#, 0.005#)
7232     q = LocalPoint(0.005#, 0.0#, 0.005#)
7233     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7234     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7236     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7237     EndEntity
7238     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7240     segment.ConstructionGeometry = False
7241     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7242     p = LocalPoint(0.005#, 0.0#, 0.005#)
7243     q = LocalPoint(0.005#, 0.0#, 0.03#)
7244     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7245     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7247     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7248     EndEntity
7249     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7251     segment.ConstructionGeometry = False
7252     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7253     p = LocalPoint(0.005#, 0.0#, 0.03#)
7254     q = LocalPoint(0.0#, 0.0#, 0.03#)
7255     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7256     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7258     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7259     EndEntity
7260     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7262     segment.ConstructionGeometry = False
7263     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
7264     p = LocalPoint(0.0#, 0.0#, 0.03#)
7265     q = LocalPoint(0.0#, 0.0#, 0.0#)
7266     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
7267     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
7269     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
7270     EndEntity
7271     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
7273     segment.ConstructionGeometry = False
7274     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
7276     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
7278     doc.SketchManager.InsertSketch True
7279     Set feature = NewestFeature()
7280     Remember "0", feature
7281     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
7282     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7284     doc.ClearSelection2 True
7285     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
7287     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
7289     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
7290     Remember "1", feature
7291     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
7292     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
7294     doc.ClearSelection2 True
7295     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
7296     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
7298     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
7299     Remember "2", feature
End Sub

Private Sub Build98()

End Sub
