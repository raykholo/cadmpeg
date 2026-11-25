Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.11.25.2 (the drawings package). It opens the parts read-only and never writes into that folder.
' Requires Windows PowerShell for zip.
Private Const swInputDimValOnCreate As Long = 10
Private Const swShowErrorsEveryRebuild As Long = 77
Private Const swWarnSaveUpdateErrors As Long = 329
Private Const swRebuildErrorAction As Long = 306
Private Const swContinueResponse_Stop As Long = 1
Private Const swDefaultTemplatePart As Long = 8
Private Const swDefaultTemplateAssembly As Long = 9
Private Const swDefaultTemplateDrawing As Long = 10
Private Const swFileLocationsDocumentTemplates As Long = 6
Private Const swOpenDocOptions_Silent As Long = 1
Private Const swDocPART As Long = 1
Private Const swViewEntityType_Edge As Long = 1
Private Const swDxfVersion As Long = 0
Private Const swDxfFormat_R2000 As Long = 3
Private Const swDetailingNoOptionSpecified As Long = 0
Private Const swOpenDocOptions_ReadOnly As Long = 2
Private Const swDelete_Absorbed As Long = 2
Private Const swCustomInfoText As Long = 30
Private Const swCustomPropertyReplaceValue As Long = 2
Private Const swCustomInfoGetResult_NotPresent As Long = 1
Private Const swDetailingDimensionStandard As Long = 13
Private Const swUnitsLinear As Long = 47
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.25.2 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.25.2"
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Documents\\FixtureBuilder (created if missing). No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
Private app As Object
Private doc As Object
Private currentFolder As String
Private loadedDocs As Collection
Private stepLabel As String
Private currentIdentity As String
Private resultRows As String
Private swMajor As Long
Private apiInputs As String
Private callInputs As String
Private mitigations As Object
Private primaryFailures As Object
Private fallbackSuccesses As Object
Private pickView As Object
' Round 22: the entities of the current selection (up to four), so a coincident mate refused with an alignment error can be made again with the same entities
' selected again (mate-align-retry). pickCount is -1 once the selection holds something that cannot be selected again (a reference by name).
Private pickEntities(3) As Object
Private pickAppends(3) As Boolean
Private pickMarks(3) As Long
Private pickCount As Long
Private replayingPicks As Boolean
Private drawingInterface As Object
Private dimensionValue As Object
Private attemptOldErrors As Boolean
Private attemptErrorsSaved As Boolean
Private Const PACKAGE_TEXT_STEP As Double = 0.012
Private Const SECTION_MARGIN As Double = 0.01
Private Const SECTION_TOLERANCE As Double = 0.005
Private packageFolder As String
Private packagePart As String
Private packageLow As Variant
Private packageHigh As Variant
Private packageViews As Object
Private packageRecords As Object
Private packageDrops As Object
Private packageSpaces As Object
Private packageOrder As String
Private packageDimCount As Long
Private packageValues() As Double
Private packageRatioN As Double
Private packageRatioD As Double
Private packageSheetW As Double
Private packageSheetH As Double
Private packageScalePending As Boolean
Private packageTitle As Object
Private packageSheetObject As Object

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim folder As String, parentFolder As String, outName As String, runFolder As String, i As Long, attempt As Long
    Dim fs As Object, oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
    Dim finishText As String, zipMade As Boolean
93     On Error GoTo Fatal
94     currentIdentity = "setup"
    stepLabel = currentIdentity & ": main SldWorks"
96     Set app = Application.SldWorks
97     Set fs = CreateObject("Scripting.FileSystemObject")
98     runFolder = PackageNewestRun(PackageOutputRoot())
99     If Not IsUnattended() Then
100         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files). The drawings go into a new folder beside it; nothing in that folder is changed.", "Dutchman Fixtures", runFolder)
    End If
102     runFolder = Trim$(runFolder)
103     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
104         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
106     If Len(runFolder) = 0 Then
107         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
108         Exit Sub
    End If
    stepLabel = currentIdentity & ": main FolderExists"
111     If Not fs.FolderExists(runFolder) Then
112         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
113         If Not IsUnattended() Then MsgBox finalMessage, vbExclamation, "SolidWorks fixtures"
114         Exit Sub
    End If
116     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
118     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
119     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
121     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
123     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
124     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
126     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
128     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
129     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
131     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
133     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
134     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
136     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
138     revision = app.RevisionNumber()
139     pieces = Split(revision, ".")
140     swMajor = CLng(pieces(0))
141     version = CStr(CLng(pieces(0)) + 1992)
142     build = "0"
143     If UBound(pieces) > 0 Then
144         build = pieces(1)
145         For i = 2 To UBound(pieces)
146             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder beside the run: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
    stepLabel = currentIdentity & ": main GetParentFolderName"
151     parentFolder = fs.GetParentFolderName(runFolder)
152     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
154     folder = fs.BuildPath(parentFolder, outName)
155     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
157     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
158         attempt = attempt + 1
159         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
161         folder = fs.BuildPath(parentFolder, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
164     fs.CreateFolder folder
165     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
167     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
169     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & fs.GetFileName(runFolder) & "; output folder " & outName
170     For i = 0 To PackageCount() - 1
171         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
173     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
175     zipMade = MakeZip(folder)
176     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
177     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
179     AppendLog folder, "setup", "finish", 0, 0, finishText
180     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
183     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
184     On Error Resume Next
185     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
186     Resume Cleanup
Cleanup:
188     On Error Resume Next
189     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
191     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
192     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
193     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
195     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
196     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
197     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
199     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
200     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
201     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
203     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
204     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
205     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
207     If Len(finalMessage) > 0 Then
208         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
210         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
212             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
215             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
217         Err.Clear
218         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else Documents\FixtureBuilder.
    Dim fs As Object, rootFolder As String
225     rootFolder = OUTPUT_FOLDER
226     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
227     If Len(rootFolder) = 0 Then
228         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageOutputRoot BuildPath"
230         rootFolder = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    End If
232     PackageOutputRoot = rootFolder
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
238     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
240     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
242     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
244         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
245             If best Is Nothing Then
246                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
248                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
253     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String
258     noun = "drawings"
259     If total = 1 Then noun = "drawing"
260     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)."
262     If zipMade Then
263         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
265         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
272     channel = FreeFile
273     Open folder & "\FixtureDrawings.log" For Append As #channel
274     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
277     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
286     On Error GoTo Failed
287     Set doc = Nothing
288     Set loadedDocs = Nothing
289     attemptErrorsSaved = False
290     started = Timer
291     identity = PackageId(index)
292     currentIdentity = identity
293     currentFolder = folder
294     Set mitigations = CreateObject("Scripting.Dictionary")
295     Set primaryFailures = CreateObject("Scripting.Dictionary")
296     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
297     apiInputs = "": callInputs = ""
298     stepLabel = identity & ": preflight"
299     status = "failed"
300     files = "[]"
301     Set fs = CreateObject("Scripting.FileSystemObject")
302     Select Case PackageState(index)
        Case 1
304             status = "not_scripted"
305             message = PackageReason(index)
        Case Else
307             If major < 26 Then
308                 status = "not_scripted"
309                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & ".sldprt") Then
311                 status = "skipped"
312                 message = "the part file is not in this folder"
            Else
314                 AttemptPackage index, folder
315                 status = "ok"
316                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
            End If
    End Select
319     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
322     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
323     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
324     status = "failed"
325     files = "[]"
326     Resume Finished
Finished:
328     On Error GoTo CleanupFailed
329     If status <> "ok" Then PackageRemoveFiles folder, identity
330     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
332         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
334         app.CloseDoc doc.GetTitle()
    End If
336     Set doc = Nothing
337     If Not loadedDocs Is Nothing Then
338         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
340             app.CloseDoc CStr(title)
        Next title
    End If
343     Set loadedDocs = Nothing
344     On Error GoTo ReportFailed
345     elapsed = Timer - started
346     If elapsed < 0 Then elapsed = elapsed + 86400#
347     PackageRow identity, status, message, files, version, build, elapsed
348     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
349     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
352     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
353     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
354     status = "failed"
355     files = "[]"
356     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
359     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
364     priorRows = resultRows
365     If Len(priorRows) > 0 Then priorRows = priorRows & ","
366     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
370     resultRows = priorRows & resultRow
371     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Sub PackageRemoveFiles(ByVal folder As String, ByVal identity As String)
    ' A drawing that did not finish leaves no half-made file behind.
    Dim fs As Object, extension As Variant, path As String
377     Set fs = CreateObject("Scripting.FileSystemObject")
378     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
380         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
382         If fs.FileExists(path) Then fs.DeleteFile path
    Next extension
End Sub

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
391     identity = currentIdentity
392     Set loadedDocs = New Collection
393     Set fs = CreateObject("Scripting.FileSystemObject")
394     template = ResolveTemplate("drawing")
395     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
397     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
398     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
399     Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": AttemptPackage Add"
401     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
403     Set doc = app.NewDocument(template, 0, 0#, 0#)
404     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
406     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
408     attemptOldErrors = doc.ShowFeatureErrorDialog
409     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
411     doc.ShowFeatureErrorDialog = False
412     BuildPackage index
413     PackageFinish
414     BlankProperties
415     BuildPackageTitle index
416     native = identity & ".slddrw"
417     pdfFile = identity & ".pdf"
418     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
420     SaveFile fs.BuildPath(folder, native)
421     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
423     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
425     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
426     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
428     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
433     stepLabel = currentIdentity & ": " & kind & " file check"
434     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
436     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
438     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
440     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partId As String, ByVal lowMm As Variant, ByVal highMm As Variant)
444     packagePart = packageFolder & "\" & partId & ".sldprt"
445     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
446     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
447     Set packageViews = CreateObject("Scripting.Dictionary")
448     Set packageRecords = CreateObject("Scripting.Dictionary")
449     Set packageDrops = CreateObject("Scripting.Dictionary")
450     Set packageSpaces = CreateObject("Scripting.Dictionary")
451     Set packageTitle = CreateObject("Scripting.Dictionary")
452     packageOrder = ""
453     packageDimCount = 0
454     packageRatioN = 1#
455     packageRatioD = 1#
456     packageSheetW = 0.297
457     packageSheetH = 0.21
458     packageScalePending = False
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
465     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
467     values = sheetObject.GetProperties2()
468     If Err.Number <> 0 Then
469         Err.Clear
470         Exit Function
    End If
472     On Error GoTo 0
473     If Not IsArray(values) Then Exit Function
474     first = LBound(values)
475     If UBound(values) - first < 6 Then Exit Function
476     same = False
477     If UBound(values) - first >= 7 Then same = values(first + 7)
478     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
484     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
486     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
487     If found = wanted Then Exit Sub
488     mitigation = "drawing-" & what & "-set"
489     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
491     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
493     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
494     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
495     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
496     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
501     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
503     Set sheetObject = drawingInterface.GetCurrentSheet()
504     Require sheetObject, "The new drawing has no current sheet"
505     Set packageSheetObject = sheetObject
506     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
507     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
508     properties = PackageSheetProperties(sheetObject)
509     If paper >= 0 Then
510         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
511         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
512         If CLng(properties(0)) <> paper Then
513             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
516             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
517             properties = PackageSheetProperties(sheetObject)
518             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
519             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
520             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
523     If Not IsEmpty(properties) Then
524         packageSheetW = CDbl(properties(5))
525         packageSheetH = CDbl(properties(6))
    End If
527     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
529     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
530     packageRatioN = numerator
531     packageRatioD = denominator
532     properties = PackageSheetProperties(sheetObject)
533     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
535         RecordMitigation "drawing-sheet-scale-from-views", True, True
536         packageScalePending = True
537         text = "unknown"
    Else
539         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
540         text = CStr(CBool(properties(4)))
    End If
542     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
548     wanted = packageRatioN / packageRatioD
549     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
551     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
553         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
555         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
557         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
559         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
560         If ownD = 0 Then
561             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
563             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
566     If packageScalePending Then
567         packageScalePending = False
568         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
575     doc.ClearSelection2 True
576     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
578     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
579     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
581     doc.ClearSelection2 True
582     PackageCheckScale created, what, ownN, ownD
583     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
588     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
590     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
592     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
594     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
596     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
597     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
599     doc.ClearSelection2 True
600     PackageCheckScale created, what, 0#, 0#
601     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
606     On Error Resume Next
607     PackageViewAxis = ViewDrop(view)
608     If Err.Number <> 0 Then
609         PackageViewAxis = -1
610         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
615     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
620     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
622     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
624     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
626     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
628     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
635     matrix = view.ModelToViewTransform.ArrayData
636     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
640     If PackageViewAxis(view) <> axisIndex Then Exit Function
641     If signValue <> 0 Then
642         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
644     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
649     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
650     found = PackageViewAxis(created)
651     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
654     matrix = created.ModelToViewTransform.ArrayData
655     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
656     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
657     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
658     Set packageViews("base") = created
659     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
661     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
666     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
667     found = PackageViewAxis(created)
668     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
670         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
672         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
673         PackageDeleteView created
674         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
675         found = PackageViewAxis(created)
676         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
677         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
679     Set packageViews(direction) = created
680     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
682     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
687     If numerator * packageRatioD <> denominator * packageRatioN Then
688         ownN = numerator
689         ownD = denominator
    End If
691     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
693     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
694     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
695     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
697     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
703     On Error Resume Next
704     Set PackageTryPlan = DimensionPlan(records, first, second)
705     failureNumber = Err.Number
706     failure = Err.Description
707     Err.Clear
708     On Error GoTo 0
709     If failureNumber <> 0 Then
710         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
711         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by one of the two selection forms D05a never needs (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
719     If plan.Count = 1 Then
720         If plan(1)("kind") = "circle" Then PackageRung = "drawing-dimension-circle-diameter"
    ElseIf plan.Count = 2 Then
722         For k = 1 To 2
723             If plan(k)("kind") = "circle" Then
724                 If Not plan(k)("faceOn") Then PackageRung = "drawing-dimension-edge-on-circles"
            End If
        Next k
    End If
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String
733     index = packageDimCount
734     packageDimCount = packageDimCount + 1
735     If index = 0 Then
736         ReDim packageValues(0)
    Else
738         ReDim Preserve packageValues(index)
    End If
740     packageValues(index) = valueMm
741     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
742     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
743     labels = Split(packageOrder, ",")
744     For k = 0 To UBound(labels)
745         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
747         If Not packageRecords.Exists(key) Then
748             Set activeView = packageViews(key)
749             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName)
750             packageDrops(key) = drop
751             packageSpaces(key) = spaceName
        End If
753         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
754         If Not plan Is Nothing Then
755             chosen = key
756             Exit For
        End If
    Next k
759     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
760     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
762     outline = activeView.GetOutline()
763     rung = PackageRung(plan)
764     If Len(rung) > 0 Then RecordMitigation rung, True, True
765     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
766     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
    stepLabel = currentIdentity & ": PackageDimension Count"
768     For k = 0 To plan.Count - 1
769         If k > 0 Then text = text & " + "
770         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
773     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
780     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
781     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
782     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
783     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
784     For a = 0 To 1
785         For b = 0 To 1
786             For c = 0 To 1
787                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
788                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
792     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box centre at the centre of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
798     first = LBound(matrix)
799     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
800     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
801     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
End Function

Private Sub PackageSection(ByVal letter As String, ByVal cutAxis As Long, ByVal lineAxis As Long, ByVal vertical As Boolean, ByVal coordinate As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    ' A section view from a line drawn in the base view, in sheet coordinates: the model points of the line go through the base view's
    ' ModelToViewTransform (model metres to sheet metres, scale and position included) and the line is extended past the view's outline.
    Dim source As Object, created As Object, segment As Object, sectionData As Object, matrix As Variant, outline As Variant
    Dim middle(2) As Double, endPoint(1) As Variant, point(2) As Double
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
    Dim firstX As Double, firstY As Double, secondX As Double, secondY As Double, placeX As Double, placeY As Double
    Dim i As Long, found As Long, side As Long, labelText As String, fitted As Variant, readText As String
    Dim sketchLine As Object, lineStart As Object, lineEnd As Object
813     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
815     matrix = source.ModelToViewTransform.ArrayData
816     For i = 0 To 2
817         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
820     outline = source.GetOutline()
821     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
822     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
823     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
824     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
825     If PackageBoxFits(matrix, outline) Then
826         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model metres to sheet metres (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box centre at the centre of the outline.
830         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
832         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
833         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
834         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
835         matrix = fitted
836         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
838     For side = 0 To 1
839         For i = 0 To 2
840             point(i) = middle(i)
        Next i
842         point(cutAxis) = coordinate * 0.001
843         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
844         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
846     If vertical Then
847         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
848         firstX = endPoint(0)(0)
849         secondX = endPoint(0)(0)
850         firstY = bottomEdge - SECTION_MARGIN
851         secondY = topEdge + SECTION_MARGIN
    Else
853         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
854         firstX = leftEdge - SECTION_MARGIN
855         secondX = rightEdge + SECTION_MARGIN
856         firstY = endPoint(0)(1)
857         secondY = endPoint(0)(1)
    End If
859     placeX = fractionX * packageSheetW
860     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
862     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
864     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
866     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
868     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
869     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
871     readText = ""
872     On Error Resume Next
873     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
875     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
877     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
879     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
880     If Err.Number <> 0 Then
881         readText = ""
882         Err.Clear
    End If
884     On Error GoTo 0
885     If Len(readText) = 0 Then
886         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
888         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
891     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
893         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
895         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
897         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
899         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
900         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
903     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
904     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
906     doc.ClearSelection2 True
907     PackageCheckScale created, "section", 0#, 0#
908     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
910     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
912     Set sectionData = created.GetSection()
913     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
915     labelText = CStr(sectionData.GetLabel())
916     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
917     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
919     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
925     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
926     If Len(listing) = 0 Then listing = "no dimensions"
927     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
933     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
935     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
937     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
939     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
940         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
942     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
948     shown = False
949     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
951     Set titleBlock = packageSheetObject.TitleBlock
952     If Err.Number <> 0 Then
953         Err.Clear
954         Set titleBlock = Nothing
    End If
956     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
958         notes = titleBlock.GetNotes()
959         If Err.Number <> 0 Then
960             Err.Clear
961             notes = Empty
        End If
    End If
964     On Error GoTo 0
965     If Not titleBlock Is Nothing Then
966         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
968         For Each key In packageTitle.Keys
969             found = False
970             If IsArray(notes) Then
971                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
973                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
976             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
980     For Each key In packageTitle.Keys
981         If Len(names) > 0 Then names = names & ", "
982         names = names & CStr(key)
    Next key
984     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
986         RecordMitigation "title-block-property-only", True, True
987         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
988         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
990         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
995     PackageCount = 7
End Function

Private Function PackageId(ByVal index As Long) As String
999     Select Case index
        Case 0: PackageId = "D11a"
        Case 1: PackageId = "D13a"
        Case 2: PackageId = "D14a"
        Case 3: PackageId = "D15a"
        Case 4: PackageId = "D16a"
        Case 5: PackageId = "D17a"
        Case 6: PackageId = "D18a"
    End Select
End Function

Private Function PackageModel(ByVal index As Long) As String
1011     Select Case index
        Case 0: PackageModel = "D04a"
        Case 1: PackageModel = "P03a"
        Case 2: PackageModel = "P03b"
        Case 3: PackageModel = "P07a"
        Case 4: PackageModel = "P08a"
        Case 5: PackageModel = "P06a"
        Case 6: PackageModel = "P06b"
    End Select
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1024     Select Case index
        Case 0: PackageState = 0
        Case 1: PackageState = 0
        Case 2: PackageState = 0
        Case 3: PackageState = 0
        Case 4: PackageState = 0
        Case 5: PackageState = 0
        Case 6: PackageState = 0
    End Select
End Function

Private Function PackageReason(ByVal index As Long) As String
1036     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1041     Select Case index
        Case 0: BuildPackage0
        Case 1: BuildPackage1
        Case 2: BuildPackage2
        Case 3: BuildPackage3
        Case 4: BuildPackage4
        Case 5: BuildPackage5
        Case 6: BuildPackage6
    End Select
End Sub

Private Sub BuildPackageTitle(ByVal index As Long)
1053     Select Case index
        Case 0: BuildPackageTitle0
        Case 1: BuildPackageTitle1
        Case 2: BuildPackageTitle2
        Case 3: BuildPackageTitle3
        Case 4: BuildPackageTitle4
        Case 5: BuildPackageTitle5
        Case 6: BuildPackageTitle6
    End Select
End Sub

Private Sub BuildPackage0()
1065     PackageStart "D04a", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1066     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1067     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1068     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1069     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1070     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1071     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1072     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1073     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1074     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1075     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1079     PackageProperty "Title", "D04a drawing"
1080     PackageProperty "DrawnBy", "Fixture Builder"
1081     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1085     PackageStart "P03a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1086     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1087     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1088     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1089     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1090     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1091     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1092     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1093     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1094     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1095     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1096     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1100     PackageProperty "Title", "P03a drawing"
1101     PackageProperty "DrawnBy", "Fixture Builder"
1102     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1106     PackageStart "P03b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1107     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1108     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1109     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1110     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1111     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1112     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1113     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1114     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1115     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1116     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1117     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1121     PackageProperty "Title", "P03b drawing"
1122     PackageProperty "DrawnBy", "Fixture Builder"
1123     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1127     PackageStart "P07a", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1128     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1129     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1130     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1131     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1132     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1133     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1134     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1135     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1136     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1137     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1138     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1139     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1143     PackageProperty "Title", "P07a drawing"
1144     PackageProperty "DrawnBy", "Fixture Builder"
1145     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1149     PackageStart "P08a", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1150     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1151     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1152     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1153     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1154     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1155     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1156     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1157     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1158     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1159     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1163     PackageProperty "Title", "P08a drawing"
1164     PackageProperty "DrawnBy", "Fixture Builder"
1165     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1169     PackageStart "P06a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1170     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1171     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1172     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1173     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1174     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1175     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1176     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1177     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1178     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1179     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1180     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1184     PackageProperty "Title", "P06a drawing"
1185     PackageProperty "DrawnBy", "Fixture Builder"
1186     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1190     PackageStart "P06b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1191     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1192     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1193     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1194     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1195     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1196     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1197     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1198     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1199     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1200     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1201     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1205     PackageProperty "Title", "P06b drawing"
1206     PackageProperty "DrawnBy", "Fixture Builder"
1207     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
1211     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
1217     On Error Resume Next
1218     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
1220     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
1222     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
1223     If Err.Number <> 0 Then ZipReady = False
1224     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
1230     On Error Resume Next
1231     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipErrorHead FileExists"
1233     If fs.FileExists(errorFile) Then
    stepLabel = currentIdentity & ": ZipErrorHead OpenTextFile"
1235         Set stream = fs.OpenTextFile(errorFile, 1)
    stepLabel = currentIdentity & ": ZipErrorHead ReadAll"
1237         text = stream.ReadAll
    stepLabel = currentIdentity & ": ZipErrorHead Close"
1239         stream.Close
    End If
1241     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
1242     If Len(text) > 300 Then text = Left$(text, 300)
1243     If Len(text) = 0 Then text = "no error text"
1244     ZipErrorHead = text
1245     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
1251     On Error Resume Next
1252     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1254     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1256     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
1257     Err.Clear
End Sub

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
1264     ZipRemoveOld folder
1265     quotedFolder = Replace(folder, "'", "''")
1266     quotedZip = Replace(folder & ".zip", "'", "''")
1267     quotedError = Replace(errorFile, "'", "''")
1268     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
1272     code = CreateObject("WScript.Shell").Run(command, 0, True)
1273     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
1275     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
1283     On Error GoTo Failed
1284     zipPath = folder & ".zip"
1285     Set fs = CreateObject("Scripting.FileSystemObject")
1286     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
1288     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
1290     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
1292     stream.Close
1293     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1295     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1297     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1299     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
1301     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
1302     started = Now
1303     lastSize = -1
1304     Do While DateDiff("s", started, Now) < 120
1305         pause = Timer + 0.25
1306         Do While Timer >= pause - 0.25 And Timer < pause
1307             DoEvents
        Loop
1309         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
1311         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
1313         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
1315             Set innerSpace = zipSpace.Items.Item(0).GetFolder
1316             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
1318                 If innerSpace.Items.Count >= wanted And size > 22 Then
1319                     If size = lastSize Then steady = steady + 1 Else steady = 0
1320                     If steady >= 8 Then
1321                         complete = True
1322                         Exit Do
                    End If
                End If
            End If
        End If
1327         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
1330     ZipWithShell = complete And ZipReady(zipPath)
1331     Exit Function
Failed:
1333     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
1339     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
1341         If mitigations.Exists(CStr(itemName)) Then
1342             If Len(text) > 0 Then text = text & " "
1343             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1346     ZipMitigationLine = "mitigations: " & text
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String
1355     zipPath = folder & ".zip"
1356     errorFile = folder & "-zip-error.txt"
1357     On Error Resume Next
1358     ZipRemoveOld folder
1359     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
1360     Err.Clear
1361     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
1362     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
1364     app.CloseAllDocuments True
1365     Err.Clear
1366     If ZipPowerShell(folder, errorFile) Then
1367         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
1368         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
1369         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
1370         MakeZip = True: Exit Function
    End If
1372     Err.Clear
1373     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
1374     RecordMitigation "zip-shell-application", True, True
1375     If ZipWithShell(folder) Then
1376         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
1377         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
1378         MakeZip = True
    Else
1380         Err.Clear
1381         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
1383     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
1388     needle = """status"":" & Quote(status) & ",""error"""
1389     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
1395     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
1396     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
1401     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
1403     TryTopologySelect = topology.Select4(appendSelection, data)
1404     Exit Function
Failed:
1406     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
1411     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
1412     mitigations(itemName) = mitigations(itemName) + 1
1413     If primaryFailed Then
1414         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
1415         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
1416         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
1422     For Each itemName In mitigations.Keys
1423         If Len(entries) > 0 Then entries = entries & " "
1424         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
1425         If primaryFailures.Exists(itemName) Then
1426             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1429     If Len(entries) = 0 Then entries = "none"
1430     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
1435     For Each itemName In mitigations.Keys
1436         If Len(entries) > 0 Then entries = entries & ","
1437         counts = "{""count"":" & CStr(mitigations(itemName))
1438         If primaryFailures.Exists(itemName) Then
1439             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
1441         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
1443     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
1448     Set fs = CreateObject("Scripting.FileSystemObject")
1449     If Len(tried) > 0 Then tried = tried & "; "
1450     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
1452     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
1459     Set fs = CreateObject("Scripting.FileSystemObject")
1460     Select Case kind
        Case "part"
1462             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
1464             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
1466             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1468     If Len(override) > 0 Then
1469         candidate = TryTemplate(override, tried)
1470         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1473     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1474     If Len(defaultTemplate) > 0 Then
1475         candidate = TryTemplate(defaultTemplate, tried)
1476         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1479     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
1481     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1483     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1485     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1487     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1489     extension = fs.GetExtensionName(filename)
1490     For Each folder In Split(folders, ";")
1491         folder = Trim$(CStr(folder))
1492         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1494             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1495             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1497             match = fs.BuildPath(folder, "*." & extension)
1498             If Len(tried) > 0 Then tried = tried & "; "
1499             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
1501             If fs.FolderExists(folder) Then
1502                 match = Dir$(match)
1503                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1505                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1506                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1507                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1512     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1516     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
1522     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1523     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1529     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1531     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1533     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
1535     Set manager = doc.Extension.CustomPropertyManager("")
1536     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
1538         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
1540         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
1543     configs = doc.GetConfigurationNames()
1544     If Not IsEmpty(configs) Then
1545         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
1547             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1548             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
1550                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
1552                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1560     text = Replace(text, "\", "\\")
1561     text = Replace(text, Chr$(34), "\" & Chr$(34))
1562     text = Replace(text, vbCr, "\r")
1563     text = Replace(text, vbLf, "\n")
1564     text = Replace(text, vbTab, "\t")
1565     For code = 0 To 31
1566         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1568     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1573     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1574     Set regex = CreateObject("VBScript.RegExp")
1575     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
1577     regex.Pattern = "[A-Za-z]:[\\/][^\s""']*"
1578     text = regex.Replace(text, "<path>")
1579     regex.Pattern = "\\\\[^\s""']+"
1580     text = regex.Replace(text, "<path>")
1581     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
1582     CleanError = regex.Replace(text, "$1<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1587     Set stream = CreateObject("ADODB.Stream")
1588     stream.Type = 2
1589     stream.Charset = "utf-8"
1590     stream.Open
1591     stream.WriteText text
1592     stream.Position = 0
1593     stream.Type = 1
1594     stream.Position = 3
1595     Set binaryStream = CreateObject("ADODB.Stream")
1596     binaryStream.Type = 1
1597     binaryStream.Open
1598     stream.CopyTo binaryStream
1599     binaryStream.SaveToFile path, 2
1600     binaryStream.Close
1601     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1607     If Not replayingPicks Then RememberPick entity, appendSelection, mark
1608     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
1610     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
1612     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
1615     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
1617     If TypeOf entity Is SldWorks.SketchSegment Then
1618         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
1620         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1622         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
1626         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1627         selected = TryTopologySelect(topology, appendSelection, data)
1628         afterSelect = before
1629         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
1631             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1632             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1633             If Select4Grew(appendSelection, before, afterSelect) Then
1634                 RecordMitigation "select4-false-but-selected", True
1635                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1636                 selected = True
            End If
        End If
1639         If Not selected Then
1640             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
1642             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1643                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1645             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
1652     If Not appendSelection Then pickCount = 0
1653     If pickCount < 0 Then Exit Sub
1654     If pickCount > 3 Then
1655         pickCount = -1
1656         Exit Sub
    End If
1658     Set pickEntities(pickCount) = entity
1659     pickAppends(pickCount) = appendSelection
1660     pickMarks(pickCount) = mark
1661     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1667     If appendSelection Then
1668         Select4Grew = (after = before + 1)
    Else
1670         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1679     If Not appendSelection Then Exit Function
1680     RecordMitigation "multiselect2-append-count", True
1681     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1682     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1683     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1684     If after <> before + 1 Then Exit Function
1685     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1686     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1692     If Not IsArray(matrix) Then Exit Function
1693     first = LBound(matrix)
1694     If UBound(matrix) - first < 12 Then Exit Function
1695     For i = 0 To 12
1696         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1698     For i = 0 To 2
1699         For j = 0 To 2
1700             dot = 0#
1701             For k = 0 To 2
1702                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1704             expected = 0#
1705             If i = j Then expected = 1#
1706             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1709     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1715     first = LBound(matrix)
1716     scaleFactor = CDbl(matrix(first + 12))
1717     For j = 0 To 2
1718         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1720     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1725     For i = LBound(values) To UBound(values)
1726         If i > LBound(values) Then text = text & ","
1727         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1729     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
1733     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
1743     matrix = view.ModelToViewTransform.ArrayData
1744     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
1745     first = LBound(matrix)
1746     For i = 0 To 5
1747         ones = 0
1748         zeros = 0
1749         For j = 0 To 2
1750             If i < 3 Then
1751                 value = CDbl(matrix(first + 3 * i + j))
            Else
1753                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
1755             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
1756             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
1758         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
1760     For i = 0 To 2
1761         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
1768     first = LBound(matrix)
1769     For j = 0 To 2
1770         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
1772     For i = 0 To 2
1773         For j = 0 To 2
1774             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
1777     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
1783     first = LBound(matrix)
1784     For i = 0 To 2
1785         For j = 0 To 2
1786             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
1789     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
1793     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
1801     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
1806     For i = 0 To 2
1807         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
1809     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
1815     stored = record(key)
1816     If convert = 0 Then
1817         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
1819         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
1830     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
1832     matrix = view.ModelToViewTransform.ArrayData
1833     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
1835     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
1836     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
1837     Set found = New Collection
1838     For Each entity In raw
    stepLabel = currentIdentity & ": DrawingEdges GetCurve"
1840         Set curve = entity.GetCurve()
1841         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": DrawingEdges IsLine"
1843             If curve.IsLine() Then
1844                 Set record = CreateObject("Scripting.Dictionary")
1845                 record("kind") = "line"
1846                 Set record("entity") = entity
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
1848                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
1850                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges Add"
1852                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": DrawingEdges CircleParams"
1855                 parameters = curve.CircleParams
1856                 Set record = CreateObject("Scripting.Dictionary")
1857                 record("kind") = "circle"
1858                 Set record("entity") = entity
1859                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: centre x, y, z, axis x, y, z, radius.
1861                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
1862                 record("radius") = CDbl(parameters(6))
    stepLabel = currentIdentity & ": DrawingEdges Add"
1864                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": DrawingEdges Count"
1869     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
1870     chosen = -1
1871     For convert = 0 To 1
1872         ok = True
1873         For Each record In found
1874             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
1875             If record("kind") = "line" Then
1876                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
1879         If ok Then
1880             chosen = convert
1881             Exit For
        End If
    Next convert
1884     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
1885     spaceName = IIf(chosen = 0, "model", "view")
1886     For Each record In found
1887         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
1888         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
1889         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its centre, 2 x radius long.
1892             axis = record("axis")
1893             If chosen = 1 Then axis = RotateToModel(matrix, axis)
1894             record("faceOn") = (Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001)
1895             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
1898     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
1904     For Each record In records
1905         If record("kind") = "line" Then
1906             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
1907                 Set PlanSingle = record
1908                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
1917     For Each record In records
1918         If record("kind") = "circle" Then
1919             If record("faceOn") Then
1920                 centre = record("a")
1921                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
1923                     Set PlanDiameter = record
1924                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen face-on and centred on the point, else a circle seen edge-on whose straight projection passes through the point perpendicular to the
    ' measuring direction, else a line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
    Dim axisFlat As Variant, centre As Variant
1936     For Each record In records
1937         If record("kind") = "circle" Then
1938             If record("faceOn") Then
1939                 If NearFlat(record("a"), point) Then
1940                     Set PlanReference = record
1941                     Exit Function
                End If
            End If
        End If
    Next record
1946     For Each record In records
1947         If record("kind") = "circle" Then
1948             If Not record("faceOn") Then
1949                 centre = record("a")
1950                 axisFlat = record("flatAxis")
1951                 runX = point(0) - centre(0)
1952                 runY = point(1) - centre(1)
                ' The line it shows runs along (-axis y, axis x): it is perpendicular to the measuring direction when that direction is the axis's.
1954                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(runX * -axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
1956                     Set PlanReference = record
1957                     Exit Function
                End If
            End If
        End If
    Next record
1962     For Each record In records
1963         If record("kind") = "line" Then
1964             a = record("a")
1965             b = record("b")
1966             runX = b(0) - a(0)
1967             runY = b(1) - a(1)
1968             size = Sqr(runX * runX + runY * runY)
1969             If size > 0.000000001 Then
1970                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
1971                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
1972                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
1973                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
1974                         Set PlanReference = record
1975                         Exit Function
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
1987     dx = second(0) - first(0)
1988     dy = second(1) - first(1)
1989     length = Sqr(dx * dx + dy * dy)
1990     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
1991     Set lineRecord = PlanSingle(records, first, second)
1992     If Not lineRecord Is Nothing Then
1993         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
1995         DimensionPlan.Add lineRecord
1996         Exit Function
    End If
1998     Set lineRecord = PlanDiameter(records, first, second, length)
1999     If Not lineRecord Is Nothing Then
2000         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2002         DimensionPlan.Add lineRecord
2003         Exit Function
    End If
2005     Set one = PlanReference(records, first, dx / length, dy / length)
2006     Set two = PlanReference(records, second, dx / length, dy / length)
2007     If one Is Nothing Or two Is Nothing Then Exit Function
2008     If one Is two Then Exit Function
2009     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2011     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
2013     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2017     On Error GoTo Failed
2018     Pick entity, appendSelection, 0
2019     TryPick = True
2020     Exit Function
Failed:
2022     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2028     For Each record In plan
2029         If Len(kinds) > 0 Then kinds = kinds & "+"
2030         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
2033     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
2035     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
2037     doc.ClearSelection2 True
2038     Set pickView = view
2039     i = 0
2040     For Each record In plan
2041         If Not TryPick(record("entity"), i > 0) Then
2042             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
2044             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2045             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2047         i = i + 1
    Next record
2049     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
2051     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
2053     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
2055     Set display = doc.AddDimension2(textX, textY, 0#)
2056     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
2058     Set dimensionValue = display.GetDimension2(0)
2059     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
2061     measured = dimensionValue.SystemValue / 0.001
2062     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
2064     doc.ClearSelection2 True
2065     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2071     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
2073     Set view = drawingInterface.GetFirstView()
2074     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
2076         Set display = view.GetFirstDisplayDimension5()
2077         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
2079             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2080             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
2082             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
2084             If seen.Exists(key) Then
2085                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
2088                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
2091             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
2094         Set view = view.GetNextView()
    Loop
2096     For i = LBound(expected) To UBound(expected)
2097         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
2099         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2100         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
2102             seen.Remove key
        Else
2104             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
2108     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2109     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
2116     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
2118     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2119     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
2121     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2122     If Err.Number = 0 Then SaveFile path
2123     failureNumber = Err.Number
2124     failure = Err.Description
2125     failingStep = stepLabel
2126     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
2128     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2129     stepLabel = failingStep
2130     On Error GoTo 0
2131     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2132     stepLabel = currentIdentity & ": DXF file check"
2133     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
2135     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
2137     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
2139     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
