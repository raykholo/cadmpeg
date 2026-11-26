Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.11.25.3 (the drawings package). It opens the parts read-only and never writes into that folder.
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
' Fixture Builder version 2026.11.25.3 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.25.3"
' The neutral value written into the summary fields SolidWorks lets a macro set (author, saved-by) before each save.
Private Const NEUTRAL_VALUE As String = "Fixture Builder"
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Public\Documents\FixtureBuilder (C:\Users\Public\Documents\FixtureBuilder), a folder without a user name in it
' (created if missing). A folder inside a user profile or a OneDrive folder is refused: see PersonalPathReason. No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
Private app As Object
Private doc As Object
Private rbStatus(2 To 5) As String
Private sweepEncoding As String
Private root As String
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
99     On Error GoTo Fatal
100     currentIdentity = "setup"
    stepLabel = currentIdentity & ": main SldWorks"
102     Set app = Application.SldWorks
103     Set fs = CreateObject("Scripting.FileSystemObject")
104     runFolder = PackageNewestRun(PackageOutputRoot())
105     If Not IsUnattended() Then
106         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files). The drawings go into a new folder beside it; nothing in that folder is changed.", "Dutchman Fixtures", runFolder)
    End If
108     runFolder = Trim$(runFolder)
109     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
110         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
112     If Len(runFolder) = 0 Then
113         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
114         Exit Sub
    End If
    stepLabel = currentIdentity & ": main FolderExists"
117     If Not fs.FolderExists(runFolder) Then
118         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
119         If Not IsUnattended() Then MsgBox finalMessage, vbExclamation, "SolidWorks fixtures"
120         Exit Sub
    End If
122     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
124     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
125     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
127     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
129     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
130     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
132     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
134     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
135     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
137     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
139     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
140     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
142     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
144     revision = app.RevisionNumber()
145     pieces = Split(revision, ".")
146     swMajor = CLng(pieces(0))
147     version = CStr(CLng(pieces(0)) + 1992)
148     build = "0"
149     If UBound(pieces) > 0 Then
150         build = pieces(1)
151         For i = 2 To UBound(pieces)
152             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder beside the run: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
    stepLabel = currentIdentity & ": main GetParentFolderName"
157     parentFolder = fs.GetParentFolderName(runFolder)
158     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
160     folder = fs.BuildPath(parentFolder, outName)
161     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
163     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
164         attempt = attempt + 1
165         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
167         folder = fs.BuildPath(parentFolder, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
170     fs.CreateFolder folder
171     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
173     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
175     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & fs.GetFileName(runFolder) & "; output folder " & outName
176     For i = 0 To PackageCount() - 1
177         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
179     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
181     zipMade = MakeZip(folder)
182     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
183     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
185     AppendLog folder, "setup", "finish", 0, 0, finishText
186     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
189     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
190     On Error Resume Next
191     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
192     Resume Cleanup
Cleanup:
194     On Error Resume Next
195     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
197     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
198     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
199     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
201     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
202     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
203     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
205     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
206     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
207     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
209     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
210     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
211     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
213     If Len(finalMessage) > 0 Then
214         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
216         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
218             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
221             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
223         Err.Clear
224         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else Documents\FixtureBuilder.
    Dim fs As Object, rootFolder As String
231     rootFolder = OUTPUT_FOLDER
232     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
233     If Len(rootFolder) = 0 Then
234         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageOutputRoot BuildPath"
236         rootFolder = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    End If
238     PackageOutputRoot = rootFolder
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
244     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
246     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
248     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
250         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
251             If best Is Nothing Then
252                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
254                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
259     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String
264     noun = "drawings"
265     If total = 1 Then noun = "drawing"
266     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)."
268     If zipMade Then
269         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
271         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
278     channel = FreeFile
279     Open folder & "\FixtureDrawings.log" For Append As #channel
280     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
283     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
292     On Error GoTo Failed
293     Set doc = Nothing
294     Set loadedDocs = Nothing
295     attemptErrorsSaved = False
296     started = Timer
297     identity = PackageId(index)
298     currentIdentity = identity
299     currentFolder = folder
300     Set mitigations = CreateObject("Scripting.Dictionary")
301     Set primaryFailures = CreateObject("Scripting.Dictionary")
302     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
303     apiInputs = "": callInputs = ""
304     stepLabel = identity & ": preflight"
305     status = "failed"
306     files = "[]"
307     Set fs = CreateObject("Scripting.FileSystemObject")
308     Select Case PackageState(index)
        Case 1
310             status = "not_scripted"
311             message = PackageReason(index)
        Case Else
313             If major < 26 Then
314                 status = "not_scripted"
315                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & ".sldprt") Then
317                 status = "skipped"
318                 message = "the part file is not in this folder"
            Else
320                 AttemptPackage index, folder
321                 status = "ok"
322                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
            End If
    End Select
325     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
328     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
329     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
330     status = "failed"
331     files = "[]"
332     Resume Finished
Finished:
334     On Error GoTo CleanupFailed
335     If status <> "ok" Then PackageRemoveFiles folder, identity
336     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
338         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
340         app.CloseDoc doc.GetTitle()
    End If
342     Set doc = Nothing
343     If Not loadedDocs Is Nothing Then
344         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
346             app.CloseDoc CStr(title)
        Next title
    End If
349     Set loadedDocs = Nothing
350     On Error GoTo ReportFailed
351     elapsed = Timer - started
352     If elapsed < 0 Then elapsed = elapsed + 86400#
353     PackageRow identity, status, message, files, version, build, elapsed
354     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
355     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
358     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
359     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
360     status = "failed"
361     files = "[]"
362     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
365     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
370     priorRows = resultRows
371     If Len(priorRows) > 0 Then priorRows = priorRows & ","
372     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
376     resultRows = priorRows & resultRow
377     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Sub PackageRemoveFiles(ByVal folder As String, ByVal identity As String)
    ' A drawing that did not finish leaves no half-made file behind.
    Dim fs As Object, extension As Variant, path As String
383     Set fs = CreateObject("Scripting.FileSystemObject")
384     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
386         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
388         If fs.FileExists(path) Then fs.DeleteFile path
    Next extension
End Sub

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
397     identity = currentIdentity
398     Set loadedDocs = New Collection
399     Set fs = CreateObject("Scripting.FileSystemObject")
400     template = ResolveTemplate("drawing")
401     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
403     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
404     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
405     Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": AttemptPackage Add"
407     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
409     Set doc = app.NewDocument(template, 0, 0#, 0#)
410     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
412     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
414     attemptOldErrors = doc.ShowFeatureErrorDialog
415     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
417     doc.ShowFeatureErrorDialog = False
418     BuildPackage index
419     PackageFinish
420     BlankProperties
421     BuildPackageTitle index
422     native = identity & ".slddrw"
423     pdfFile = identity & ".pdf"
424     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
426     SaveFile fs.BuildPath(folder, native)
427     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
429     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
431     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
432     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
434     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
439     stepLabel = currentIdentity & ": " & kind & " file check"
440     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
442     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
444     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
446     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partId As String, ByVal lowMm As Variant, ByVal highMm As Variant)
450     packagePart = packageFolder & "\" & partId & ".sldprt"
451     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
452     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
453     Set packageViews = CreateObject("Scripting.Dictionary")
454     Set packageRecords = CreateObject("Scripting.Dictionary")
455     Set packageDrops = CreateObject("Scripting.Dictionary")
456     Set packageSpaces = CreateObject("Scripting.Dictionary")
457     Set packageTitle = CreateObject("Scripting.Dictionary")
458     packageOrder = ""
459     packageDimCount = 0
460     packageRatioN = 1#
461     packageRatioD = 1#
462     packageSheetW = 0.297
463     packageSheetH = 0.21
464     packageScalePending = False
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
471     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
473     values = sheetObject.GetProperties2()
474     If Err.Number <> 0 Then
475         Err.Clear
476         Exit Function
    End If
478     On Error GoTo 0
479     If Not IsArray(values) Then Exit Function
480     first = LBound(values)
481     If UBound(values) - first < 6 Then Exit Function
482     same = False
483     If UBound(values) - first >= 7 Then same = values(first + 7)
484     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
490     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
492     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
493     If found = wanted Then Exit Sub
494     mitigation = "drawing-" & what & "-set"
495     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
497     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
499     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
500     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
501     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
502     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
507     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
509     Set sheetObject = drawingInterface.GetCurrentSheet()
510     Require sheetObject, "The new drawing has no current sheet"
511     Set packageSheetObject = sheetObject
512     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
513     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
514     properties = PackageSheetProperties(sheetObject)
515     If paper >= 0 Then
516         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
517         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
518         If CLng(properties(0)) <> paper Then
519             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
522             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
523             properties = PackageSheetProperties(sheetObject)
524             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
525             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
526             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
529     If Not IsEmpty(properties) Then
530         packageSheetW = CDbl(properties(5))
531         packageSheetH = CDbl(properties(6))
    End If
533     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
535     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
536     packageRatioN = numerator
537     packageRatioD = denominator
538     properties = PackageSheetProperties(sheetObject)
539     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
541         RecordMitigation "drawing-sheet-scale-from-views", True, True
542         packageScalePending = True
543         text = "unknown"
    Else
545         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
546         text = CStr(CBool(properties(4)))
    End If
548     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
554     wanted = packageRatioN / packageRatioD
555     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
557     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
559         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
561         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
563         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
565         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
566         If ownD = 0 Then
567             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
569             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
572     If packageScalePending Then
573         packageScalePending = False
574         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
581     doc.ClearSelection2 True
582     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
584     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
585     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
587     doc.ClearSelection2 True
588     PackageCheckScale created, what, ownN, ownD
589     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
594     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
596     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
598     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
600     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
602     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
603     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
605     doc.ClearSelection2 True
606     PackageCheckScale created, what, 0#, 0#
607     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
612     On Error Resume Next
613     PackageViewAxis = ViewDrop(view)
614     If Err.Number <> 0 Then
615         PackageViewAxis = -1
616         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
621     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
626     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
628     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
630     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
632     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
634     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
641     matrix = view.ModelToViewTransform.ArrayData
642     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
646     If PackageViewAxis(view) <> axisIndex Then Exit Function
647     If signValue <> 0 Then
648         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
650     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
655     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
656     found = PackageViewAxis(created)
657     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
660     matrix = created.ModelToViewTransform.ArrayData
661     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
662     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
663     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
664     Set packageViews("base") = created
665     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
667     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
672     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
673     found = PackageViewAxis(created)
674     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
676         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
678         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
679         PackageDeleteView created
680         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
681         found = PackageViewAxis(created)
682         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
683         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
685     Set packageViews(direction) = created
686     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
688     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
693     If numerator * packageRatioD <> denominator * packageRatioN Then
694         ownN = numerator
695         ownD = denominator
    End If
697     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
699     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
700     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
701     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
703     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
709     On Error Resume Next
710     Set PackageTryPlan = DimensionPlan(records, first, second)
711     failureNumber = Err.Number
712     failure = Err.Description
713     Err.Clear
714     On Error GoTo 0
715     If failureNumber <> 0 Then
716         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
717         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
725     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
727         If plan(k).Exists("rung") Then
728             PackageRung = plan(k)("rung")
729             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
737     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
739     Set display = view.GetFirstDisplayDimension5()
740     Do While Not display Is Nothing
741         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
743         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
746     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
747     failure = Err.Number
748     Err.Clear
749     On Error GoTo 0
750     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long
756     index = packageDimCount
757     packageDimCount = packageDimCount + 1
758     If index = 0 Then
759         ReDim packageValues(0)
    Else
761         ReDim Preserve packageValues(index)
    End If
763     packageValues(index) = valueMm
764     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
765     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
766     labels = Split(packageOrder, ",")
767     For k = 0 To UBound(labels)
768         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
770         If Not packageRecords.Exists(key) Then
771             Set activeView = packageViews(key)
772             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName)
773             packageDrops(key) = drop
774             packageSpaces(key) = spaceName
        End If
776         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
777         If Not plan Is Nothing Then
778             chosen = key
779             Exit For
        End If
    Next k
782     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
783     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
785     outline = activeView.GetOutline()
786     rung = PackageRung(plan)
787     If Len(rung) > 0 Then RecordMitigation rung, True, True
788     On Error Resume Next
789     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
790     failureNumber = Err.Number
791     failure = Err.Description
792     Err.Clear
793     On Error GoTo 0
794     If failureNumber <> 0 Then
795         found = InStr(1, failure, "measured ", vbTextCompare)
796         If rung = "drawing-dimension-edge-on-circles" And found > 0 Then
797             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, InStr(found, failure, " mm, not", vbTextCompare) - found - 9) & " mm, not centre to centre (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
799         Err.Raise failureNumber, , failure
    End If
801     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
802     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (centre, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
806         For k = 1 To plan.Count
807             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
810         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
811         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
814     For k = 0 To plan.Count - 1
815         If k > 0 Then text = text & " + "
816         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
819     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
826     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
827     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
828     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
829     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
830     For a = 0 To 1
831         For b = 0 To 1
832             For c = 0 To 1
833                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
834                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
838     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box centre at the centre of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
844     first = LBound(matrix)
845     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
846     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
847     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
859     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
861     matrix = source.ModelToViewTransform.ArrayData
862     For i = 0 To 2
863         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
866     outline = source.GetOutline()
867     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
868     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
869     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
870     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
871     If PackageBoxFits(matrix, outline) Then
872         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model metres to sheet metres (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box centre at the centre of the outline.
876         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
878         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
879         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
880         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
881         matrix = fitted
882         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
884     For side = 0 To 1
885         For i = 0 To 2
886             point(i) = middle(i)
        Next i
888         point(cutAxis) = coordinate * 0.001
889         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
890         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
892     If vertical Then
893         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
894         firstX = endPoint(0)(0)
895         secondX = endPoint(0)(0)
896         firstY = bottomEdge - SECTION_MARGIN
897         secondY = topEdge + SECTION_MARGIN
    Else
899         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
900         firstX = leftEdge - SECTION_MARGIN
901         secondX = rightEdge + SECTION_MARGIN
902         firstY = endPoint(0)(1)
903         secondY = endPoint(0)(1)
    End If
905     placeX = fractionX * packageSheetW
906     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
908     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
910     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
912     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
914     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
915     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
917     readText = ""
918     On Error Resume Next
919     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
921     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
923     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
925     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
926     If Err.Number <> 0 Then
927         readText = ""
928         Err.Clear
    End If
930     On Error GoTo 0
931     If Len(readText) = 0 Then
932         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
934         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
937     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
939         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
941         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
943         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
945         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
946         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
949     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
950     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
952     doc.ClearSelection2 True
953     PackageCheckScale created, "section", 0#, 0#
954     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
956     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
958     Set sectionData = created.GetSection()
959     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
961     labelText = CStr(sectionData.GetLabel())
962     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
963     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
965     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
971     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
972     If Len(listing) = 0 Then listing = "no dimensions"
973     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
979     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
981     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
983     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
985     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
986         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
988     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
994     shown = False
995     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
997     Set titleBlock = packageSheetObject.TitleBlock
998     If Err.Number <> 0 Then
999         Err.Clear
1000         Set titleBlock = Nothing
    End If
1002     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1004         notes = titleBlock.GetNotes()
1005         If Err.Number <> 0 Then
1006             Err.Clear
1007             notes = Empty
        End If
    End If
1010     On Error GoTo 0
1011     If Not titleBlock Is Nothing Then
1012         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1014         For Each key In packageTitle.Keys
1015             found = False
1016             If IsArray(notes) Then
1017                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1019                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1022             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1026     For Each key In packageTitle.Keys
1027         If Len(names) > 0 Then names = names & ", "
1028         names = names & CStr(key)
    Next key
1030     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1032         RecordMitigation "title-block-property-only", True, True
1033         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1034         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1036         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1041     PackageCount = 9
End Function

Private Function PackageId(ByVal index As Long) As String
1045     Select Case index
        Case 0: PackageId = "D10a"
        Case 1: PackageId = "D11a"
        Case 2: PackageId = "D12a"
        Case 3: PackageId = "D13a"
        Case 4: PackageId = "D14a"
        Case 5: PackageId = "D15a"
        Case 6: PackageId = "D16a"
        Case 7: PackageId = "D17a"
        Case 8: PackageId = "D18a"
    End Select
End Function

Private Function PackageModel(ByVal index As Long) As String
1059     Select Case index
        Case 0: PackageModel = "F04a"
        Case 1: PackageModel = "D04a"
        Case 2: PackageModel = "D06a"
        Case 3: PackageModel = "P03a"
        Case 4: PackageModel = "P03b"
        Case 5: PackageModel = "P07a"
        Case 6: PackageModel = "P08a"
        Case 7: PackageModel = "P06a"
        Case 8: PackageModel = "P06b"
    End Select
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1074     Select Case index
        Case 0: PackageState = 0
        Case 1: PackageState = 0
        Case 2: PackageState = 0
        Case 3: PackageState = 0
        Case 4: PackageState = 0
        Case 5: PackageState = 0
        Case 6: PackageState = 0
        Case 7: PackageState = 0
        Case 8: PackageState = 0
    End Select
End Function

Private Function PackageReason(ByVal index As Long) As String
1088     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1093     Select Case index
        Case 0: BuildPackage0
        Case 1: BuildPackage1
        Case 2: BuildPackage2
        Case 3: BuildPackage3
        Case 4: BuildPackage4
        Case 5: BuildPackage5
        Case 6: BuildPackage6
        Case 7: BuildPackage7
        Case 8: BuildPackage8
    End Select
End Sub

Private Sub BuildPackageTitle(ByVal index As Long)
1107     Select Case index
        Case 0: BuildPackageTitle0
        Case 1: BuildPackageTitle1
        Case 2: BuildPackageTitle2
        Case 3: BuildPackageTitle3
        Case 4: BuildPackageTitle4
        Case 5: BuildPackageTitle5
        Case 6: BuildPackageTitle6
        Case 7: BuildPackageTitle7
        Case 8: BuildPackageTitle8
    End Select
End Sub

Private Sub BuildPackage0()
1121     PackageStart "F04a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1122     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1123     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1124     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1125     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1126     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1127     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1128     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1129     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1130     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1131     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1132     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1136     PackageProperty "Title", "F04a drawing"
1137     PackageProperty "DrawnBy", "Fixture Builder"
1138     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1142     PackageStart "D04a", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1143     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1144     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1145     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1146     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1147     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1148     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1149     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1150     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1151     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1152     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1156     PackageProperty "Title", "D04a drawing"
1157     PackageProperty "DrawnBy", "Fixture Builder"
1158     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1162     PackageStart "D06a", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1163     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1164     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1165     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1166     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1167     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1168     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1169     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1170     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1171     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1172     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1173     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1177     PackageProperty "Title", "D06a drawing"
1178     PackageProperty "DrawnBy", "Fixture Builder"
1179     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1183     PackageStart "P03a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1184     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1185     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1186     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1187     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1188     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1189     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1190     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1191     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1192     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1193     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1194     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1198     PackageProperty "Title", "P03a drawing"
1199     PackageProperty "DrawnBy", "Fixture Builder"
1200     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1204     PackageStart "P03b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1205     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1206     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1207     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1208     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1209     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1210     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1211     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1212     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1213     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1214     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1215     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1219     PackageProperty "Title", "P03b drawing"
1220     PackageProperty "DrawnBy", "Fixture Builder"
1221     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1225     PackageStart "P07a", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1226     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1227     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1228     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1229     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1230     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1231     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1232     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1233     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1234     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1235     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1236     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1237     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1241     PackageProperty "Title", "P07a drawing"
1242     PackageProperty "DrawnBy", "Fixture Builder"
1243     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1247     PackageStart "P08a", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1248     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1249     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1250     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1251     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1252     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1253     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1254     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1255     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1256     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1257     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1261     PackageProperty "Title", "P08a drawing"
1262     PackageProperty "DrawnBy", "Fixture Builder"
1263     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1267     PackageStart "P06a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1268     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1269     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1270     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1271     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1272     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1273     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1274     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1275     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1276     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1277     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1278     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1282     PackageProperty "Title", "P06a drawing"
1283     PackageProperty "DrawnBy", "Fixture Builder"
1284     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1288     PackageStart "P06b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1289     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1290     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1291     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1292     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1293     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1294     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1295     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1296     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1297     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1298     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1299     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1303     PackageProperty "Title", "P06b drawing"
1304     PackageProperty "DrawnBy", "Fixture Builder"
1305     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
1309     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

' ---------------------------------------------------------------- personal-path check
' SolidWorks stores the full path of every file an assembly or a drawing references inside that file (a drawing also keeps its sheet
' format and template path), so an output folder or a template under the person's profile, a OneDrive folder or a folder named after
' them would put their user name into every file in the zip. Rules, in order, on the lower-cased path: inside %USERPROFILE%; a folder
' whose name is, or (for a user name of 3 or more characters that is not a common word) contains, %USERNAME%; a folder whose name
' contains "onedrive"; a folder under \Users\<name> (any drive, 8.3 short names included) where <name> is not Public.
' PersonalPathReason returns "" when the folder is neutral, else the refusal text, which never repeats the folder.
Private Function EnvText(ByVal variable As String) As String
    ' WScript.Shell reads the variable as UTF-16: Environ$ would turn a Cyrillic or CJK user name into "?" before any rule saw it.
    ' MYDOCUMENTS is the (possibly redirected) Documents folder, which has no environment variable.
    Dim value As String
1323     On Error Resume Next
1324     If variable = "MYDOCUMENTS" Then
    stepLabel = currentIdentity & ": EnvText SpecialFolders"
1326         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
    stepLabel = currentIdentity & ": EnvText ExpandEnvironmentStrings"
1329         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
1330         If value = "%" & variable & "%" Then value = ""
    End If
1332     If Err.Number <> 0 Then value = ""
1333     Err.Clear
1334     EnvText = Trim$(value)
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
1342     inside = (Len(user) >= 3)
1343     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
1344     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
1348     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function LeafOf(ByVal normal As String) As String
1352     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
1357     For i = 1 To Len(text)
1358         ch = Mid$(text, i, 1)
1359         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
1360         result = result & ch
    Next i
1362     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
1367     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
1373     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
1379     result = text
1380     If Len(needle) > 0 Then
1381         If NameInsideComponents(LCase$(needle)) Then
    stepLabel = currentIdentity & ": ScrubNeedle Pattern"
1383             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
    stepLabel = currentIdentity & ": ScrubNeedle Replace"
1385             result = regex.Replace(result, "$1" & marker)
        Else
    stepLabel = currentIdentity & ": ScrubNeedle Pattern"
1388             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
    stepLabel = currentIdentity & ": ScrubNeedle Replace"
1390             result = regex.Replace(result, "$1" & marker)
        End If
    End If
1393     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 3) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
1404     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
1405     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
1406     result = text
1407     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PrivacyScrub Global"
1409     regex.Global = True
    stepLabel = currentIdentity & ": PrivacyScrub IgnoreCase"
1411     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1413     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1415     result = regex.Replace(result, "$1<user>$2<path>")
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1417     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1419     result = regex.Replace(result, "$1<user>")
1420     roots(0) = EnvText("USERPROFILE")
1421     roots(1) = EnvText("OneDrive")
1422     roots(2) = EnvText("OneDriveCommercial")
1423     roots(3) = EnvText("MYDOCUMENTS")
1424     For k = 0 To 3
1425         If Len(roots(k)) > 0 Then
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1427             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1429             result = regex.Replace(result, "<user>$1<path>")
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1431             regex.Pattern = RootPattern(roots(k))
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1433             result = regex.Replace(result, "<user>")
        End If
    Next k
1436     names(0) = EnvText("USERNAME")
1437     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
1439     If Len(names(1)) > Len(names(0)) Then
1440         swap = names(0)
1441         names(0) = names(1)
1442         names(1) = swap
    End If
1444     machines(0) = EnvText("COMPUTERNAME")
1445     machines(1) = EnvText("USERDOMAIN")
1446     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
1447     For k = 0 To 1
1448         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
1450     For k = 0 To 2
1451         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1454     regex.Pattern = "(^|[^\\\w:])(?:\\\\){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1456     result = regex.Replace(result, "$1<share>")
1457     PrivacyScrub = result
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
1463     On Error Resume Next
1464     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
1466     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
1468     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
1469     If Err.Number <> 0 Then ZipReady = False
1470     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
1476     On Error Resume Next
1477     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipErrorHead FileExists"
1479     If fs.FileExists(errorFile) Then
    stepLabel = currentIdentity & ": ZipErrorHead OpenTextFile"
1481         Set stream = fs.OpenTextFile(errorFile, 1)
    stepLabel = currentIdentity & ": ZipErrorHead ReadAll"
1483         text = stream.ReadAll
    stepLabel = currentIdentity & ": ZipErrorHead Close"
1485         stream.Close
    End If
1487     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
1488     If Len(text) > 300 Then text = Left$(text, 300)
1489     If Len(text) = 0 Then text = "no error text"
1490     ZipErrorHead = PrivacyScrub(text)
1491     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
1497     On Error Resume Next
1498     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1500     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1502     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
1503     Err.Clear
End Sub

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
1510     ZipRemoveOld folder
1511     quotedFolder = Replace(folder, "'", "''")
1512     quotedZip = Replace(folder & ".zip", "'", "''")
1513     quotedError = Replace(errorFile, "'", "''")
1514     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
1518     code = CreateObject("WScript.Shell").Run(command, 0, True)
1519     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
1521     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
1529     On Error GoTo Failed
1530     zipPath = folder & ".zip"
1531     Set fs = CreateObject("Scripting.FileSystemObject")
1532     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
1534     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
1536     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
1538     stream.Close
1539     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1541     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1543     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1545     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
1547     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
1548     started = Now
1549     lastSize = -1
1550     Do While DateDiff("s", started, Now) < 120
1551         pause = Timer + 0.25
1552         Do While Timer >= pause - 0.25 And Timer < pause
1553             DoEvents
        Loop
1555         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
1557         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
1559         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
1561             Set innerSpace = zipSpace.Items.Item(0).GetFolder
1562             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
1564                 If innerSpace.Items.Count >= wanted And size > 22 Then
1565                     If size = lastSize Then steady = steady + 1 Else steady = 0
1566                     If steady >= 8 Then
1567                         complete = True
1568                         Exit Do
                    End If
                End If
            End If
        End If
1573         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
1576     ZipWithShell = complete And ZipReady(zipPath)
1577     Exit Function
Failed:
1579     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
1585     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
1587         If mitigations.Exists(CStr(itemName)) Then
1588             If Len(text) > 0 Then text = text & " "
1589             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1592     ZipMitigationLine = "mitigations: " & text
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String
1601     zipPath = folder & ".zip"
1602     errorFile = folder & "-zip-error.txt"
1603     On Error Resume Next
1604     ZipRemoveOld folder
1605     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
1606     Err.Clear
1607     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
1608     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
1610     app.CloseAllDocuments True
1611     Err.Clear
1612     If ZipPowerShell(folder, errorFile) Then
1613         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
1614         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
1615         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
1616         MakeZip = True: Exit Function
    End If
1618     Err.Clear
1619     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
1620     RecordMitigation "zip-shell-application", True, True
1621     If ZipWithShell(folder) Then
1622         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
1623         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
1624         MakeZip = True
    Else
1626         Err.Clear
1627         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
1629     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
1634     needle = """status"":" & Quote(status) & ",""error"""
1635     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
1641     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
1642     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
1647     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
1649     TryTopologySelect = topology.Select4(appendSelection, data)
1650     Exit Function
Failed:
1652     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
1657     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
1658     mitigations(itemName) = mitigations(itemName) + 1
1659     If primaryFailed Then
1660         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
1661         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
1662         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
1668     For Each itemName In mitigations.Keys
1669         If Len(entries) > 0 Then entries = entries & " "
1670         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
1671         If primaryFailures.Exists(itemName) Then
1672             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1675     If Len(entries) = 0 Then entries = "none"
1676     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
1681     For Each itemName In mitigations.Keys
1682         If Len(entries) > 0 Then entries = entries & ","
1683         counts = "{""count"":" & CStr(mitigations(itemName))
1684         If primaryFailures.Exists(itemName) Then
1685             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
1687         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
1689     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
1694     Set fs = CreateObject("Scripting.FileSystemObject")
1695     If Len(tried) > 0 Then tried = tried & "; "
1696     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
1698     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
1705     Set fs = CreateObject("Scripting.FileSystemObject")
1706     Select Case kind
        Case "part"
1708             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
1710             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
1712             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1714     If Len(override) > 0 Then
1715         candidate = TryTemplate(override, tried)
1716         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1719     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1720     If Len(defaultTemplate) > 0 Then
1721         candidate = TryTemplate(defaultTemplate, tried)
1722         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1725     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
1727     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1729     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1731     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1733     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1735     extension = fs.GetExtensionName(filename)
1736     For Each folder In Split(folders, ";")
1737         folder = Trim$(CStr(folder))
1738         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1740             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1741             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1743             match = fs.BuildPath(folder, "*." & extension)
1744             If Len(tried) > 0 Then tried = tried & "; "
1745             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
1747             If fs.FolderExists(folder) Then
1748                 match = Dir$(match)
1749                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1751                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1752                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1753                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1758     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1762     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
1768     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1769     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
1770     ExportGuard path
1771     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    ' Right after SolidWorks writes a DXF or a PDF the builder made: a DXF is text and is scrubbed like one; a PDF is scanned for the names (not
    ' rewritten). A PDF with a name in it, or either file that cannot be read, is deleted and the row fails. The .sld* files are compressed and
    ' are not scanned (the stamp in them is documented); a STEP file has its own guard.
    Dim fs As Object, ext As String, text As String, cleaned As String, failed As Boolean
1779     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
1781     ext = LCase$(fs.GetExtensionName(path))
1782     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
1784     If Not fs.FileExists(path) Then Exit Sub
1785     On Error Resume Next
1786     If ext = "dxf" Then
1787         text = SweepRead(path)
1788         If Err.Number = 0 Then
1789             cleaned = PrivacyScrub(text)
1790             If cleaned <> text Then SweepWrite path, cleaned
        End If
1792         failed = (Err.Number <> 0)
    Else
1794         failed = StrayHasNeedle(path)
1795         If Err.Number <> 0 Then failed = True
    End If
1797     Err.Clear
1798     On Error GoTo 0
1799     If failed Then
1800         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
1801         Err.Raise 5, , "privacy: " & ext & " carried a personal name"
    End If
End Sub

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
1808     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
1810     value = CStr(doc.SummaryInfo(field))
1811     If Err.Number <> 0 Then
1812         Err.Clear
1813         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
1815         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
1817         result = NEUTRAL_VALUE
    Else
1819         result = "set by SolidWorks (redacted)"
    End If
1821     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
1826     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
1832     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
1837     For field = 2 To 5
1838         status = SummaryStatus(field)
1839         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
1845     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepText Type"
1847     stream.Type = 2
    stepLabel = currentIdentity & ": SweepText Charset"
1849     stream.Charset = charset
    stepLabel = currentIdentity & ": SweepText Open"
1851     stream.Open
    stepLabel = currentIdentity & ": SweepText LoadFromFile"
1853     stream.LoadFromFile path
    stepLabel = currentIdentity & ": SweepText ReadText"
1855     text = stream.ReadText
    stepLabel = currentIdentity & ": SweepText Close"
1857     stream.Close
1858     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
1864     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepReencodes Type"
1866     stream.Type = 2
    stepLabel = currentIdentity & ": SweepReencodes Charset"
1868     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": SweepReencodes Open"
1870     stream.Open
    stepLabel = currentIdentity & ": SweepReencodes WriteText"
1872     stream.WriteText text
    stepLabel = currentIdentity & ": SweepReencodes Position"
1874     stream.Position = 0
    stepLabel = currentIdentity & ": SweepReencodes Type"
1876     stream.Type = 1
    stepLabel = currentIdentity & ": SweepReencodes Position"
1878     stream.Position = 3
    stepLabel = currentIdentity & ": SweepReencodes Read"
1880     again = stream.Read
    stepLabel = currentIdentity & ": SweepReencodes Close"
1882     stream.Close
1883     same = (UBound(again) = UBound(bytes))
1884     If same Then
1885         For i = 0 To UBound(bytes)
1886             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
1889     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
1897     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepRead Type"
1899     stream.Type = 1
    stepLabel = currentIdentity & ": SweepRead Open"
1901     stream.Open
    stepLabel = currentIdentity & ": SweepRead LoadFromFile"
1903     stream.LoadFromFile path
    stepLabel = currentIdentity & ": SweepRead Size"
1905     size = stream.Size
1906     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
1907     If size = 0 Then
    stepLabel = currentIdentity & ": SweepRead Close"
1909         stream.Close
1910         sweepEncoding = "utf-8"
1911         SweepRead = ""
1912         Exit Function
    End If
    stepLabel = currentIdentity & ": SweepRead Read"
1915     bytes = stream.Read
    stepLabel = currentIdentity & ": SweepRead Close"
1917     stream.Close
1918     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
1919         sweepEncoding = "utf-16-le-bom"
1920         SweepRead = SweepText(path, "unicode")
1921         Exit Function
    End If
1923     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
1924         sweepEncoding = "utf-16-be-bom"
1925         SweepRead = SweepText(path, "unicodeFFFE")
1926         Exit Function
    End If
1928     If size >= 3 Then
1929         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
1930             sweepEncoding = "utf-8-bom"
1931             SweepRead = SweepText(path, "utf-8")
1932             Exit Function
        End If
    End If
1935     For i = 0 To UBound(bytes)
1936         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
1938     text = SweepText(path, "utf-8")
1939     If SweepReencodes(text, bytes) Then
1940         sweepEncoding = "utf-8"
1941         SweepRead = text
1942         Exit Function
    End If
1944     sweepEncoding = "ansi"
1945     channel = FreeFile
1946     Open path For Binary Access Read As #channel
1947     text = Space$(LOF(channel))
1948     Get #channel, , text
1949     Close #channel
1950     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
1956     Select Case sweepEncoding
        Case "utf-8"
1958             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
1960             Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepWrite Type"
1962             stream.Type = 2
1963             If sweepEncoding = "utf-16-le-bom" Then
    stepLabel = currentIdentity & ": SweepWrite Charset"
1965                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
    stepLabel = currentIdentity & ": SweepWrite Charset"
1968                 stream.Charset = "unicodeFFFE"
            Else
    stepLabel = currentIdentity & ": SweepWrite Charset"
1971                 stream.Charset = "utf-8"
            End If
    stepLabel = currentIdentity & ": SweepWrite Open"
1974             stream.Open
    stepLabel = currentIdentity & ": SweepWrite WriteText"
1976             stream.WriteText text
    stepLabel = currentIdentity & ": SweepWrite SaveToFile"
1978             stream.SaveToFile path, 2
    stepLabel = currentIdentity & ": SweepWrite Close"
1980             stream.Close
        Case Else
1982             Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": SweepWrite FileExists"
1984             If fs.FileExists(path) Then fs.DeleteFile path, True
1985             channel = FreeFile
1986             Open path For Binary Access Write As #channel
1987             Put #channel, , text
1988             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
1995     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": ReadLatin1 Type"
1997     stream.Type = 2
    stepLabel = currentIdentity & ": ReadLatin1 Charset"
1999     stream.Charset = "iso-8859-1"
    stepLabel = currentIdentity & ": ReadLatin1 Open"
2001     stream.Open
    stepLabel = currentIdentity & ": ReadLatin1 LoadFromFile"
2003     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadLatin1 Size"
2005     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
    stepLabel = currentIdentity & ": ReadLatin1 ReadText"
2007     text = stream.ReadText
    stepLabel = currentIdentity & ": ReadLatin1 Close"
2009     stream.Close
2010     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
2016     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": BytesAsLatin1 Type"
2018     stream.Type = 2
    stepLabel = currentIdentity & ": BytesAsLatin1 Charset"
2020     stream.Charset = charset
    stepLabel = currentIdentity & ": BytesAsLatin1 Open"
2022     stream.Open
    stepLabel = currentIdentity & ": BytesAsLatin1 WriteText"
2024     stream.WriteText text
    stepLabel = currentIdentity & ": BytesAsLatin1 Position"
2026     stream.Position = 0
    stepLabel = currentIdentity & ": BytesAsLatin1 Type"
2028     stream.Type = 1
2029     If charset = "utf-8" Then skip = 3
2030     If charset = "unicode" Then skip = 2
    stepLabel = currentIdentity & ": BytesAsLatin1 Position"
2032     stream.Position = skip
    stepLabel = currentIdentity & ": BytesAsLatin1 Size"
2034     If stream.Size > skip Then
    stepLabel = currentIdentity & ": BytesAsLatin1 Read"
2036         bytes = stream.Read
2037         For i = 0 To UBound(bytes)
2038             result = result & ChrW(bytes(i))
        Next i
    End If
    stepLabel = currentIdentity & ": BytesAsLatin1 Close"
2042     stream.Close
2043     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
2049     ok = True
2050     For i = 1 To Len(text)
2051         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
2053     If ok Then
2054         For i = 1 To Len(text)
2055             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
2058     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
2064     For code = 65 To 90
2065         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
2067     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
2075     unit = 1
2076     If wide Then unit = 2
2077     If Len(needle) > 0 Then
2078         pos = InStr(1, data, needle, vbBinaryCompare)
2079         Do While pos > 0 And Not found
2080             before = ""
2081             after = ""
2082             If pos > unit Then before = Mid$(data, pos - unit, 1)
2083             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
2084             If word Then
2085                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
2087                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
2089             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
2092     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
2100     data = AsciiLower(ReadLatin1(path, 4194304))
2101     words(0) = EnvText("USERNAME")
2102     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
2103     words(2) = EnvText("COMPUTERNAME")
2104     words(3) = EnvText("USERDOMAIN")
2105     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
2106     For k = 0 To 4
2107         word = words(k)
2108         If Len(word) > 0 Then
2109             isWord = NameInsideComponents(LCase$(word))
2110             forms(0) = word
2111             forms(1) = LCase$(word)
2112             forms(2) = UCase$(word)
2113             For f = 0 To 2
2114                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
2115                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
2116                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
2117                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                End If
            Next f
        End If
    Next k
2122     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
2127     For attempt = 1 To 3
2128         If Not done Then
2129             On Error Resume Next
2130             Err.Clear
    stepLabel = currentIdentity & ": SweepDelete FileExists"
2132             If fs.FileExists(path) Then fs.DeleteFile path, True
    stepLabel = currentIdentity & ": SweepDelete FileExists"
2134             done = (Err.Number = 0 And Not fs.FileExists(path))
2135             Err.Clear
2136             On Error GoTo 0
        End If
    Next attempt
2139     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
2144     For attempt = 1 To 3
2145         If Not done Then
2146             On Error Resume Next
2147             Err.Clear
    stepLabel = currentIdentity & ": SweepTruncate CreateTextFile" & " " & apiInputs & " " & callInputs
2149             fs.CreateTextFile(path, True).Close
2150             done = (Err.Number = 0)
2151             Err.Clear
2152             On Error GoTo 0
        End If
    Next attempt
2155     SweepTruncate = done
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2163     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2165     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2167     doc.SummaryInfo(4) = ""
2168     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2170     doc.SummaryInfo(5) = NEUTRAL_VALUE
2171     Err.Clear
2172     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
2174     Set manager = doc.Extension.CustomPropertyManager("")
2175     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
2177         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
2179         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
2182     configs = doc.GetConfigurationNames()
2183     If Not IsEmpty(configs) Then
2184         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
2186             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
2187             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
2189                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
2191                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
2199     text = Replace(text, "\", "\\")
2200     text = Replace(text, Chr$(34), "\" & Chr$(34))
2201     text = Replace(text, vbCr, "\r")
2202     text = Replace(text, vbLf, "\n")
2203     text = Replace(text, vbTab, "\t")
2204     For code = 0 To 31
2205         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
2207     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
2212     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
2213     Set regex = CreateObject("VBScript.RegExp")
2214     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
2218     text = PrivacyScrub(text)
2219     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
2220     text = regex.Replace(text, "<path>")
2221     regex.Pattern = "\\\\[^\s""']+"
2222     text = regex.Replace(text, "<path>")
2223     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
2224     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
2229     Set stream = CreateObject("ADODB.Stream")
2230     stream.Type = 2
2231     stream.Charset = "utf-8"
2232     stream.Open
2233     stream.WriteText text
2234     stream.Position = 0
2235     stream.Type = 1
2236     stream.Position = 3
2237     Set binaryStream = CreateObject("ADODB.Stream")
2238     binaryStream.Type = 1
2239     binaryStream.Open
2240     stream.CopyTo binaryStream
2241     binaryStream.SaveToFile path, 2
2242     binaryStream.Close
2243     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
2249     If Not replayingPicks Then RememberPick entity, appendSelection, mark
2250     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
2252     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
2254     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
2257     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
2259     If TypeOf entity Is SldWorks.SketchSegment Then
2260         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
2262         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
2264         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
2268         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
2269         selected = TryTopologySelect(topology, appendSelection, data)
2270         afterSelect = before
2271         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
2273             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
2274             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
2275             If Select4Grew(appendSelection, before, afterSelect) Then
2276                 RecordMitigation "select4-false-but-selected", True
2277                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
2278                 selected = True
            End If
        End If
2281         If Not selected Then
2282             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
2284             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
2285                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
2287             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
2294     If Not appendSelection Then pickCount = 0
2295     If pickCount < 0 Then Exit Sub
2296     If pickCount > 3 Then
2297         pickCount = -1
2298         Exit Sub
    End If
2300     Set pickEntities(pickCount) = entity
2301     pickAppends(pickCount) = appendSelection
2302     pickMarks(pickCount) = mark
2303     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
2309     If appendSelection Then
2310         Select4Grew = (after = before + 1)
    Else
2312         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
2321     If Not appendSelection Then Exit Function
2322     RecordMitigation "multiselect2-append-count", True
2323     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
2324     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
2325     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
2326     If after <> before + 1 Then Exit Function
2327     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
2328     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2334     If Not IsArray(matrix) Then Exit Function
2335     first = LBound(matrix)
2336     If UBound(matrix) - first < 12 Then Exit Function
2337     For i = 0 To 12
2338         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2340     For i = 0 To 2
2341         For j = 0 To 2
2342             dot = 0#
2343             For k = 0 To 2
2344                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2346             expected = 0#
2347             If i = j Then expected = 1#
2348             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2351     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2357     first = LBound(matrix)
2358     scaleFactor = CDbl(matrix(first + 12))
2359     For j = 0 To 2
2360         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2362     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2367     For i = LBound(values) To UBound(values)
2368         If i > LBound(values) Then text = text & ","
2369         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2371     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2375     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
2385     matrix = view.ModelToViewTransform.ArrayData
2386     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2387     first = LBound(matrix)
2388     For i = 0 To 5
2389         ones = 0
2390         zeros = 0
2391         For j = 0 To 2
2392             If i < 3 Then
2393                 value = CDbl(matrix(first + 3 * i + j))
            Else
2395                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2397             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2398             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2400         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2402     For i = 0 To 2
2403         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2410     first = LBound(matrix)
2411     For j = 0 To 2
2412         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2414     For i = 0 To 2
2415         For j = 0 To 2
2416             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2419     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
2425     first = LBound(matrix)
2426     For i = 0 To 2
2427         For j = 0 To 2
2428             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2431     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2435     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2443     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2448     For i = 0 To 2
2449         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2451     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2457     stored = record(key)
2458     If convert = 0 Then
2459         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2461         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
2472     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
2474     matrix = view.ModelToViewTransform.ArrayData
2475     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
2477     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2478     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2479     Set found = New Collection
2480     For Each entity In raw
    stepLabel = currentIdentity & ": DrawingEdges GetCurve"
2482         Set curve = entity.GetCurve()
2483         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": DrawingEdges IsLine"
2485             If curve.IsLine() Then
2486                 Set record = CreateObject("Scripting.Dictionary")
2487                 record("kind") = "line"
2488                 Set record("entity") = entity
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
2490                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
2492                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges Add"
2494                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": DrawingEdges CircleParams"
2497                 parameters = curve.CircleParams
2498                 Set record = CreateObject("Scripting.Dictionary")
2499                 record("kind") = "circle"
2500                 Set record("entity") = entity
2501                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: centre x, y, z, axis x, y, z, radius.
2503                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
2504                 record("radius") = CDbl(parameters(6))
2505                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": DrawingEdges Add"
2507                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": DrawingEdges Count"
2512     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2513     chosen = -1
2514     For convert = 0 To 1
2515         ok = True
2516         For Each record In found
2517             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2518             If record("kind") = "line" Then
2519                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2522         If ok Then
2523             chosen = convert
2524             Exit For
        End If
    Next convert
2527     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2528     spaceName = IIf(chosen = 0, "model", "view")
2529     For Each record In found
2530         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2531         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
2532         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its centre, 2 x radius long.
2535             axis = record("axis")
2536             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
2538             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
2539             If Abs(size - 1#) > 0.000001 Then
2540                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
2542                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
2544                 record("faceOn") = 0
            Else
2546                 record("faceOn") = -1
            End If
2548             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
2551     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2557     For Each record In records
2558         If record("kind") = "line" Then
2559             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2560                 Set PlanSingle = record
2561                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
2570     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
2572     For Each key In record.Keys
2573         If IsObject(record(key)) Then
2574             Set copy(key) = record(key)
        Else
2576             copy(key) = record(key)
        End If
    Next key
2579     copy("rung") = rung
2580     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
2586     For Each record In records
2587         If record("kind") = "circle" Then
2588             If record("faceOn") = 1 Then
2589                 centre = record("a")
2590                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
2592                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
2593                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2603     For Each record In records
2604         If record("kind") = "line" Then
2605             a = record("a")
2606             b = record("b")
2607             runX = b(0) - a(0)
2608             runY = b(1) - a(1)
2609             size = Sqr(runX * runX + runY * runY)
2610             If size > 0.000000001 Then
2611                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2612                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2613                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2614                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2615                         Set PlanLine = record
2616                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
2627     For Each record In records
2628         If record("kind") = "circle" Then
2629             If NearFlat(record("a"), point) Then
2630                 Set PlanReference = record
2631                 Exit Function
            End If
        End If
    Next record
2635     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its centre, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
2642     For Each record In records
2643         If record("kind") = "circle" Then
2644             If record("faceOn") = 0 Then
2645                 centre = record("a")
2646                 axisFlat = record("flatAxis")
2647                 runX = point(0) - centre(0)
2648                 runY = point(1) - centre(1)
2649                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
2651                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
2652                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
2663     dx = second(0) - first(0)
2664     dy = second(1) - first(1)
2665     length = Sqr(dx * dx + dy * dy)
2666     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2667     Set lineRecord = PlanSingle(records, first, second)
2668     If Not lineRecord Is Nothing Then
2669         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2671         DimensionPlan.Add lineRecord
2672         Exit Function
    End If
2674     Set one = PlanReference(records, first, dx / length, dy / length)
2675     Set two = PlanReference(records, second, dx / length, dy / length)
2676     If Not one Is Nothing And Not two Is Nothing Then
2677         If Not one Is two Then
2678             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2680             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
2682             DimensionPlan.Add two
2683             Exit Function
        End If
    End If
2686     Set lineRecord = PlanDiameter(records, first, second, length)
2687     If Not lineRecord Is Nothing Then
2688         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2690         DimensionPlan.Add lineRecord
2691         Exit Function
    End If
2693     Set one = PlanRim(records, first, dx / length, dy / length)
2694     Set two = PlanRim(records, second, dx / length, dy / length)
2695     If one Is Nothing And two Is Nothing Then Exit Function
2696     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
2697     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
2698     If one Is Nothing Or two Is Nothing Then Exit Function
2699     If one("entity") Is two("entity") Then Exit Function
2700     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2702     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
2704     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2708     On Error GoTo Failed
2709     Pick entity, appendSelection, 0
2710     TryPick = True
2711     Exit Function
Failed:
2713     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2719     For Each record In plan
2720         If Len(kinds) > 0 Then kinds = kinds & "+"
2721         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
2724     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
2726     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
2728     doc.ClearSelection2 True
2729     Set pickView = view
2730     i = 0
2731     For Each record In plan
2732         If Not TryPick(record("entity"), i > 0) Then
2733             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
2735             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2736             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2738         i = i + 1
    Next record
2740     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
2742     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
2744     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
2746     Set display = doc.AddDimension2(textX, textY, 0#)
2747     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
2749     Set dimensionValue = display.GetDimension2(0)
2750     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
2752     measured = dimensionValue.SystemValue / 0.001
2753     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
2755     doc.ClearSelection2 True
2756     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2762     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
2764     Set view = drawingInterface.GetFirstView()
2765     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
2767         Set display = view.GetFirstDisplayDimension5()
2768         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
2770             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2771             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
2773             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
2775             If seen.Exists(key) Then
2776                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
2779                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
2782             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
2785         Set view = view.GetNextView()
    Loop
2787     For i = LBound(expected) To UBound(expected)
2788         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
2790         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2791         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
2793             seen.Remove key
        Else
2795             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
2799     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2800     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
2807     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
2809     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2810     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
2812     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2813     If Err.Number = 0 Then SaveFile path
2814     failureNumber = Err.Number
2815     failure = Err.Description
2816     failingStep = stepLabel
2817     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
2819     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2820     stepLabel = failingStep
2821     On Error GoTo 0
2822     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2823     stepLabel = currentIdentity & ": DXF file check"
2824     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
2826     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
2828     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
2830     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
