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

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long
718     index = packageDimCount
719     packageDimCount = packageDimCount + 1
720     If index = 0 Then
721         ReDim packageValues(0)
    Else
723         ReDim Preserve packageValues(index)
    End If
725     packageValues(index) = valueMm
726     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
727     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
728     labels = Split(packageOrder, ",")
729     For k = 0 To UBound(labels)
730         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
732         If Not packageRecords.Exists(key) Then
733             Set activeView = packageViews(key)
734             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName)
735             packageDrops(key) = drop
736             packageSpaces(key) = spaceName
        End If
738         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
739         If Not plan Is Nothing Then
740             chosen = key
741             Exit For
        End If
    Next k
744     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
745     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
747     outline = activeView.GetOutline()
748     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
    stepLabel = currentIdentity & ": PackageDimension Count"
750     For k = 0 To plan.Count - 1
751         If k > 0 Then text = text & " + "
752         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
755     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
762     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
763     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
764     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
765     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
766     For a = 0 To 1
767         For b = 0 To 1
768             For c = 0 To 1
769                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
770                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
774     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box centre at the centre of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
780     first = LBound(matrix)
781     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
782     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
783     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
795     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
797     matrix = source.ModelToViewTransform.ArrayData
798     For i = 0 To 2
799         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
802     outline = source.GetOutline()
803     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
804     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
805     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
806     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
807     If PackageBoxFits(matrix, outline) Then
808         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model metres to sheet metres (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box centre at the centre of the outline.
812         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
814         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
815         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
816         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
817         matrix = fitted
818         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
820     For side = 0 To 1
821         For i = 0 To 2
822             point(i) = middle(i)
        Next i
824         point(cutAxis) = coordinate * 0.001
825         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
826         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
828     If vertical Then
829         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
830         firstX = endPoint(0)(0)
831         secondX = endPoint(0)(0)
832         firstY = bottomEdge - SECTION_MARGIN
833         secondY = topEdge + SECTION_MARGIN
    Else
835         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
836         firstX = leftEdge - SECTION_MARGIN
837         secondX = rightEdge + SECTION_MARGIN
838         firstY = endPoint(0)(1)
839         secondY = endPoint(0)(1)
    End If
841     placeX = fractionX * packageSheetW
842     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
844     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
846     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
848     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
850     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
851     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
853     readText = ""
854     On Error Resume Next
855     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
857     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
859     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
861     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
862     If Err.Number <> 0 Then
863         readText = ""
864         Err.Clear
    End If
866     On Error GoTo 0
867     If Len(readText) = 0 Then
868         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
870         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
873     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
875         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
877         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
879         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
881         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
882         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
885     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
886     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
888     doc.ClearSelection2 True
889     PackageCheckScale created, "section", 0#, 0#
890     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
892     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
894     Set sectionData = created.GetSection()
895     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
897     labelText = CStr(sectionData.GetLabel())
898     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
899     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
901     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
907     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
908     If Len(listing) = 0 Then listing = "no dimensions"
909     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
915     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
917     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
919     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
921     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
922         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
924     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
930     shown = False
931     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
933     Set titleBlock = packageSheetObject.TitleBlock
934     If Err.Number <> 0 Then
935         Err.Clear
936         Set titleBlock = Nothing
    End If
938     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
940         notes = titleBlock.GetNotes()
941         If Err.Number <> 0 Then
942             Err.Clear
943             notes = Empty
        End If
    End If
946     On Error GoTo 0
947     If Not titleBlock Is Nothing Then
948         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
950         For Each key In packageTitle.Keys
951             found = False
952             If IsArray(notes) Then
953                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
955                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
958             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
962     For Each key In packageTitle.Keys
963         If Len(names) > 0 Then names = names & ", "
964         names = names & CStr(key)
    Next key
966     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
968         RecordMitigation "title-block-property-only", True, True
969         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
970         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
972         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
977     PackageCount = 1
End Function

Private Function PackageId(ByVal index As Long) As String
981     Select Case index
        Case 0: PackageId = "D11a"
    End Select
End Function

Private Function PackageModel(ByVal index As Long) As String
987     Select Case index
        Case 0: PackageModel = "D04a"
    End Select
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
994     Select Case index
        Case 0: PackageState = 0
    End Select
End Function

Private Function PackageReason(ByVal index As Long) As String
1000     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1005     Select Case index
        Case 0: BuildPackage0
    End Select
End Sub

Private Sub BuildPackageTitle(ByVal index As Long)
1011     Select Case index
    End Select
End Sub

Private Sub BuildPackage0()
1016     PackageStart "D04a", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1017     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1018     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1019     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1020     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1021     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1022     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1023     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1024     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1025     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1026     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Function IsUnattended() As Boolean
1030     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
1036     On Error Resume Next
1037     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
1039     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
1041     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
1042     If Err.Number <> 0 Then ZipReady = False
1043     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
1049     On Error Resume Next
1050     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipErrorHead FileExists"
1052     If fs.FileExists(errorFile) Then
    stepLabel = currentIdentity & ": ZipErrorHead OpenTextFile"
1054         Set stream = fs.OpenTextFile(errorFile, 1)
    stepLabel = currentIdentity & ": ZipErrorHead ReadAll"
1056         text = stream.ReadAll
    stepLabel = currentIdentity & ": ZipErrorHead Close"
1058         stream.Close
    End If
1060     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
1061     If Len(text) > 300 Then text = Left$(text, 300)
1062     If Len(text) = 0 Then text = "no error text"
1063     ZipErrorHead = text
1064     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
1070     On Error Resume Next
1071     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1073     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1075     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
1076     Err.Clear
End Sub

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
1083     ZipRemoveOld folder
1084     quotedFolder = Replace(folder, "'", "''")
1085     quotedZip = Replace(folder & ".zip", "'", "''")
1086     quotedError = Replace(errorFile, "'", "''")
1087     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
1091     code = CreateObject("WScript.Shell").Run(command, 0, True)
1092     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
1094     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
1102     On Error GoTo Failed
1103     zipPath = folder & ".zip"
1104     Set fs = CreateObject("Scripting.FileSystemObject")
1105     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
1107     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
1109     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
1111     stream.Close
1112     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1114     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1116     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1118     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
1120     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
1121     started = Now
1122     lastSize = -1
1123     Do While DateDiff("s", started, Now) < 120
1124         pause = Timer + 0.25
1125         Do While Timer >= pause - 0.25 And Timer < pause
1126             DoEvents
        Loop
1128         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
1130         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
1132         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
1134             Set innerSpace = zipSpace.Items.Item(0).GetFolder
1135             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
1137                 If innerSpace.Items.Count >= wanted And size > 22 Then
1138                     If size = lastSize Then steady = steady + 1 Else steady = 0
1139                     If steady >= 8 Then
1140                         complete = True
1141                         Exit Do
                    End If
                End If
            End If
        End If
1146         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
1149     ZipWithShell = complete And ZipReady(zipPath)
1150     Exit Function
Failed:
1152     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
1158     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
1160         If mitigations.Exists(CStr(itemName)) Then
1161             If Len(text) > 0 Then text = text & " "
1162             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1165     ZipMitigationLine = "mitigations: " & text
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String
1174     zipPath = folder & ".zip"
1175     errorFile = folder & "-zip-error.txt"
1176     On Error Resume Next
1177     ZipRemoveOld folder
1178     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
1179     Err.Clear
1180     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
1181     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
1183     app.CloseAllDocuments True
1184     Err.Clear
1185     If ZipPowerShell(folder, errorFile) Then
1186         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
1187         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
1188         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
1189         MakeZip = True: Exit Function
    End If
1191     Err.Clear
1192     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
1193     RecordMitigation "zip-shell-application", True, True
1194     If ZipWithShell(folder) Then
1195         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
1196         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
1197         MakeZip = True
    Else
1199         Err.Clear
1200         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
1202     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
1207     needle = """status"":" & Quote(status) & ",""error"""
1208     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
1214     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
1215     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
1220     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
1222     TryTopologySelect = topology.Select4(appendSelection, data)
1223     Exit Function
Failed:
1225     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
1230     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
1231     mitigations(itemName) = mitigations(itemName) + 1
1232     If primaryFailed Then
1233         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
1234         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
1235         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
1241     For Each itemName In mitigations.Keys
1242         If Len(entries) > 0 Then entries = entries & " "
1243         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
1244         If primaryFailures.Exists(itemName) Then
1245             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1248     If Len(entries) = 0 Then entries = "none"
1249     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
1254     For Each itemName In mitigations.Keys
1255         If Len(entries) > 0 Then entries = entries & ","
1256         counts = "{""count"":" & CStr(mitigations(itemName))
1257         If primaryFailures.Exists(itemName) Then
1258             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
1260         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
1262     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
1267     Set fs = CreateObject("Scripting.FileSystemObject")
1268     If Len(tried) > 0 Then tried = tried & "; "
1269     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
1271     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
1278     Set fs = CreateObject("Scripting.FileSystemObject")
1279     Select Case kind
        Case "part"
1281             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
1283             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
1285             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1287     If Len(override) > 0 Then
1288         candidate = TryTemplate(override, tried)
1289         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1292     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1293     If Len(defaultTemplate) > 0 Then
1294         candidate = TryTemplate(defaultTemplate, tried)
1295         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1298     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
1300     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1302     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1304     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1306     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1308     extension = fs.GetExtensionName(filename)
1309     For Each folder In Split(folders, ";")
1310         folder = Trim$(CStr(folder))
1311         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1313             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1314             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1316             match = fs.BuildPath(folder, "*." & extension)
1317             If Len(tried) > 0 Then tried = tried & "; "
1318             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
1320             If fs.FolderExists(folder) Then
1321                 match = Dir$(match)
1322                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1324                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1325                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1326                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1331     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1335     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
1341     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1342     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1348     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1350     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1352     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
1354     Set manager = doc.Extension.CustomPropertyManager("")
1355     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
1357         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
1359         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
1362     configs = doc.GetConfigurationNames()
1363     If Not IsEmpty(configs) Then
1364         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
1366             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1367             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
1369                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
1371                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1379     text = Replace(text, "\", "\\")
1380     text = Replace(text, Chr$(34), "\" & Chr$(34))
1381     text = Replace(text, vbCr, "\r")
1382     text = Replace(text, vbLf, "\n")
1383     text = Replace(text, vbTab, "\t")
1384     For code = 0 To 31
1385         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1387     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1392     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
1393     Set regex = CreateObject("VBScript.RegExp")
1394     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
1396     regex.Pattern = "[A-Za-z]:[\\/][^\s""']*"
1397     text = regex.Replace(text, "<path>")
1398     regex.Pattern = "\\\\[^\s""']+"
1399     text = regex.Replace(text, "<path>")
1400     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
1401     CleanError = regex.Replace(text, "$1<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1406     Set stream = CreateObject("ADODB.Stream")
1407     stream.Type = 2
1408     stream.Charset = "utf-8"
1409     stream.Open
1410     stream.WriteText text
1411     stream.Position = 0
1412     stream.Type = 1
1413     stream.Position = 3
1414     Set binaryStream = CreateObject("ADODB.Stream")
1415     binaryStream.Type = 1
1416     binaryStream.Open
1417     stream.CopyTo binaryStream
1418     binaryStream.SaveToFile path, 2
1419     binaryStream.Close
1420     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1426     If Not replayingPicks Then RememberPick entity, appendSelection, mark
1427     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
1429     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
1431     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
1434     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
1436     If TypeOf entity Is SldWorks.SketchSegment Then
1437         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
1439         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1441         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
1445         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1446         selected = TryTopologySelect(topology, appendSelection, data)
1447         afterSelect = before
1448         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
1450             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1451             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1452             If Select4Grew(appendSelection, before, afterSelect) Then
1453                 RecordMitigation "select4-false-but-selected", True
1454                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1455                 selected = True
            End If
        End If
1458         If Not selected Then
1459             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
1461             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1462                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1464             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
1471     If Not appendSelection Then pickCount = 0
1472     If pickCount < 0 Then Exit Sub
1473     If pickCount > 3 Then
1474         pickCount = -1
1475         Exit Sub
    End If
1477     Set pickEntities(pickCount) = entity
1478     pickAppends(pickCount) = appendSelection
1479     pickMarks(pickCount) = mark
1480     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1486     If appendSelection Then
1487         Select4Grew = (after = before + 1)
    Else
1489         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1498     If Not appendSelection Then Exit Function
1499     RecordMitigation "multiselect2-append-count", True
1500     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1501     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1502     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1503     If after <> before + 1 Then Exit Function
1504     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1505     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1511     If Not IsArray(matrix) Then Exit Function
1512     first = LBound(matrix)
1513     If UBound(matrix) - first < 12 Then Exit Function
1514     For i = 0 To 12
1515         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1517     For i = 0 To 2
1518         For j = 0 To 2
1519             dot = 0#
1520             For k = 0 To 2
1521                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1523             expected = 0#
1524             If i = j Then expected = 1#
1525             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1528     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1534     first = LBound(matrix)
1535     scaleFactor = CDbl(matrix(first + 12))
1536     For j = 0 To 2
1537         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1539     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1544     For i = LBound(values) To UBound(values)
1545         If i > LBound(values) Then text = text & ","
1546         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1548     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
1552     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
1562     matrix = view.ModelToViewTransform.ArrayData
1563     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
1564     first = LBound(matrix)
1565     For i = 0 To 5
1566         ones = 0
1567         zeros = 0
1568         For j = 0 To 2
1569             If i < 3 Then
1570                 value = CDbl(matrix(first + 3 * i + j))
            Else
1572                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
1574             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
1575             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
1577         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
1579     For i = 0 To 2
1580         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
1587     first = LBound(matrix)
1588     For j = 0 To 2
1589         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
1591     For i = 0 To 2
1592         For j = 0 To 2
1593             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
1596     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
1600     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
1608     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
1613     For i = 0 To 2
1614         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
1616     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
1622     stored = record(key)
1623     If convert = 0 Then
1624         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
1626         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
1637     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
1639     matrix = view.ModelToViewTransform.ArrayData
1640     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
1642     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
1643     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
1644     Set found = New Collection
1645     For Each entity In raw
    stepLabel = currentIdentity & ": DrawingEdges GetCurve"
1647         Set curve = entity.GetCurve()
1648         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": DrawingEdges IsLine"
1650             If curve.IsLine() Then
1651                 Set record = CreateObject("Scripting.Dictionary")
1652                 record("kind") = "line"
1653                 Set record("entity") = entity
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
1655                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
1657                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges Add"
1659                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": DrawingEdges CircleParams"
1662                 parameters = curve.CircleParams
1663                 Set record = CreateObject("Scripting.Dictionary")
1664                 record("kind") = "circle"
1665                 Set record("entity") = entity
1666                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
    stepLabel = currentIdentity & ": DrawingEdges Add"
1668                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": DrawingEdges Count"
1673     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
1674     chosen = -1
1675     For convert = 0 To 1
1676         ok = True
1677         For Each record In found
1678             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
1679             If record("kind") = "line" Then
1680                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
1683         If ok Then
1684             chosen = convert
1685             Exit For
        End If
    Next convert
1688     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
1689     spaceName = IIf(chosen = 0, "model", "view")
1690     For Each record In found
1691         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
1692         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
    Next record
1694     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
1700     For Each record In records
1701         If record("kind") = "line" Then
1702             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
1703                 Set PlanSingle = record
1704                 Exit Function
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
1713     For Each record In records
1714         If record("kind") = "circle" Then
1715             If NearFlat(record("a"), point) Then
1716                 Set PlanReference = record
1717                 Exit Function
            End If
        End If
    Next record
1721     For Each record In records
1722         If record("kind") = "line" Then
1723             a = record("a")
1724             b = record("b")
1725             runX = b(0) - a(0)
1726             runY = b(1) - a(1)
1727             size = Sqr(runX * runX + runY * runY)
1728             If size > 0.000000001 Then
1729                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
1730                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
1731                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
1732                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
1733                         Set PlanReference = record
1734                         Exit Function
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
1746     dx = second(0) - first(0)
1747     dy = second(1) - first(1)
1748     length = Sqr(dx * dx + dy * dy)
1749     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
1750     Set lineRecord = PlanSingle(records, first, second)
1751     If Not lineRecord Is Nothing Then
1752         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
1754         DimensionPlan.Add lineRecord
1755         Exit Function
    End If
1757     Set one = PlanReference(records, first, dx / length, dy / length)
1758     Set two = PlanReference(records, second, dx / length, dy / length)
1759     If one Is Nothing Or two Is Nothing Then Exit Function
1760     If one Is two Then Exit Function
1761     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
1763     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
1765     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
1769     On Error GoTo Failed
1770     Pick entity, appendSelection, 0
1771     TryPick = True
1772     Exit Function
Failed:
1774     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
1780     For Each record In plan
1781         If Len(kinds) > 0 Then kinds = kinds & "+"
1782         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
1785     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
1787     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
1789     doc.ClearSelection2 True
1790     Set pickView = view
1791     i = 0
1792     For Each record In plan
1793         If Not TryPick(record("entity"), i > 0) Then
1794             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
1796             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
1797             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
1799         i = i + 1
    Next record
1801     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
1803     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
1805     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
1807     Set display = doc.AddDimension2(textX, textY, 0#)
1808     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
1810     Set dimensionValue = display.GetDimension2(0)
1811     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
1813     measured = dimensionValue.SystemValue / 0.001
1814     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
1816     doc.ClearSelection2 True
1817     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
1823     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
1825     Set view = drawingInterface.GetFirstView()
1826     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
1828         Set display = view.GetFirstDisplayDimension5()
1829         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
1831             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
1832             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
1834             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
1836             If seen.Exists(key) Then
1837                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
1840                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
1843             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
1846         Set view = view.GetNextView()
    Loop
1848     For i = LBound(expected) To UBound(expected)
1849         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
1851         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
1852         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
1854             seen.Remove key
        Else
1856             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
1860     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
1861     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
1868     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
1870     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
1871     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
1873     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
1874     If Err.Number = 0 Then SaveFile path
1875     failureNumber = Err.Number
1876     failure = Err.Description
1877     failingStep = stepLabel
1878     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
1880     app.SetUserPreferenceIntegerValue swDxfVersion, previous
1881     stepLabel = failingStep
1882     On Error GoTo 0
1883     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
1884     stepLabel = currentIdentity & ": DXF file check"
1885     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
1887     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
1889     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
1891     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
