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
97     On Error GoTo Fatal
98     currentIdentity = "setup"
    stepLabel = currentIdentity & ": main SldWorks"
100     Set app = Application.SldWorks
101     Set fs = CreateObject("Scripting.FileSystemObject")
102     runFolder = PackageNewestRun(PackageOutputRoot())
103     If Not IsUnattended() Then
104         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files). The drawings go into a new folder beside it; nothing in that folder is changed.", "Dutchman Fixtures", runFolder)
    End If
106     runFolder = Trim$(runFolder)
107     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
108         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
110     If Len(runFolder) = 0 Then
111         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
112         Exit Sub
    End If
    stepLabel = currentIdentity & ": main FolderExists"
115     If Not fs.FolderExists(runFolder) Then
116         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
117         If Not IsUnattended() Then MsgBox finalMessage, vbExclamation, "SolidWorks fixtures"
118         Exit Sub
    End If
120     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
122     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
123     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
125     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
127     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
128     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
130     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
132     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
133     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
135     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
137     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
138     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
140     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
142     revision = app.RevisionNumber()
143     pieces = Split(revision, ".")
144     swMajor = CLng(pieces(0))
145     version = CStr(CLng(pieces(0)) + 1992)
146     build = "0"
147     If UBound(pieces) > 0 Then
148         build = pieces(1)
149         For i = 2 To UBound(pieces)
150             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder beside the run: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
    stepLabel = currentIdentity & ": main GetParentFolderName"
155     parentFolder = fs.GetParentFolderName(runFolder)
156     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
158     folder = fs.BuildPath(parentFolder, outName)
159     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
161     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
162         attempt = attempt + 1
163         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
165         folder = fs.BuildPath(parentFolder, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
168     fs.CreateFolder folder
169     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
171     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
173     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & fs.GetFileName(runFolder) & "; output folder " & outName
174     For i = 0 To PackageCount() - 1
175         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
177     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
179     zipMade = MakeZip(folder)
180     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
181     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
183     AppendLog folder, "setup", "finish", 0, 0, finishText
184     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
187     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
188     On Error Resume Next
189     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
190     Resume Cleanup
Cleanup:
192     On Error Resume Next
193     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
195     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
196     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
197     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
199     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
200     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
201     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
203     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
204     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
205     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
207     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
208     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
209     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
211     If Len(finalMessage) > 0 Then
212         If Not IsUnattended() Then MsgBox finalMessage
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
214         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
216             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
219             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
221         Err.Clear
222         MsgBox finishText, vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else Documents\FixtureBuilder.
    Dim fs As Object, rootFolder As String
229     rootFolder = OUTPUT_FOLDER
230     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
231     If Len(rootFolder) = 0 Then
232         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageOutputRoot BuildPath"
234         rootFolder = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    End If
236     PackageOutputRoot = rootFolder
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
242     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
244     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
246     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
248         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
249             If best Is Nothing Then
250                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
252                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
257     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String
262     noun = "drawings"
263     If total = 1 Then noun = "drawing"
264     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)."
266     If zipMade Then
267         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
269         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
276     channel = FreeFile
277     Open folder & "\FixtureDrawings.log" For Append As #channel
278     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
281     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
290     On Error GoTo Failed
291     Set doc = Nothing
292     Set loadedDocs = Nothing
293     attemptErrorsSaved = False
294     started = Timer
295     identity = PackageId(index)
296     currentIdentity = identity
297     currentFolder = folder
298     Set mitigations = CreateObject("Scripting.Dictionary")
299     Set primaryFailures = CreateObject("Scripting.Dictionary")
300     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
301     apiInputs = "": callInputs = ""
302     stepLabel = identity & ": preflight"
303     status = "failed"
304     files = "[]"
305     Set fs = CreateObject("Scripting.FileSystemObject")
306     Select Case PackageState(index)
        Case 1
308             status = "not_scripted"
309             message = PackageReason(index)
        Case Else
311             If major < 26 Then
312                 status = "not_scripted"
313                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & ".sldprt") Then
315                 status = "skipped"
316                 message = "the part file is not in this folder"
            Else
318                 AttemptPackage index, folder
319                 status = "ok"
320                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
            End If
    End Select
323     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
326     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
327     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
328     status = "failed"
329     files = "[]"
330     Resume Finished
Finished:
332     On Error GoTo CleanupFailed
333     If status <> "ok" Then PackageRemoveFiles folder, identity
334     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
336         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
338         app.CloseDoc doc.GetTitle()
    End If
340     Set doc = Nothing
341     If Not loadedDocs Is Nothing Then
342         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
344             app.CloseDoc CStr(title)
        Next title
    End If
347     Set loadedDocs = Nothing
348     On Error GoTo ReportFailed
349     elapsed = Timer - started
350     If elapsed < 0 Then elapsed = elapsed + 86400#
351     PackageRow identity, status, message, files, version, build, elapsed
352     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
353     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
356     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
357     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
358     status = "failed"
359     files = "[]"
360     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
363     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
368     priorRows = resultRows
369     If Len(priorRows) > 0 Then priorRows = priorRows & ","
370     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
374     resultRows = priorRows & resultRow
375     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Sub PackageRemoveFiles(ByVal folder As String, ByVal identity As String)
    ' A drawing that did not finish leaves no half-made file behind.
    Dim fs As Object, extension As Variant, path As String
381     Set fs = CreateObject("Scripting.FileSystemObject")
382     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
384         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
386         If fs.FileExists(path) Then fs.DeleteFile path
    Next extension
End Sub

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
395     identity = currentIdentity
396     Set loadedDocs = New Collection
397     Set fs = CreateObject("Scripting.FileSystemObject")
398     template = ResolveTemplate("drawing")
399     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
401     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
402     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
403     Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": AttemptPackage Add"
405     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
407     Set doc = app.NewDocument(template, 0, 0#, 0#)
408     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
410     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
412     attemptOldErrors = doc.ShowFeatureErrorDialog
413     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
415     doc.ShowFeatureErrorDialog = False
416     BuildPackage index
417     PackageFinish
418     BlankProperties
419     BuildPackageTitle index
420     native = identity & ".slddrw"
421     pdfFile = identity & ".pdf"
422     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
424     SaveFile fs.BuildPath(folder, native)
425     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
427     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
429     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
430     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
432     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
437     stepLabel = currentIdentity & ": " & kind & " file check"
438     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
440     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
442     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
444     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partId As String, ByVal lowMm As Variant, ByVal highMm As Variant)
448     packagePart = packageFolder & "\" & partId & ".sldprt"
449     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
450     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
451     Set packageViews = CreateObject("Scripting.Dictionary")
452     Set packageRecords = CreateObject("Scripting.Dictionary")
453     Set packageDrops = CreateObject("Scripting.Dictionary")
454     Set packageSpaces = CreateObject("Scripting.Dictionary")
455     Set packageTitle = CreateObject("Scripting.Dictionary")
456     packageOrder = ""
457     packageDimCount = 0
458     packageRatioN = 1#
459     packageRatioD = 1#
460     packageSheetW = 0.297
461     packageSheetH = 0.21
462     packageScalePending = False
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
469     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
471     values = sheetObject.GetProperties2()
472     If Err.Number <> 0 Then
473         Err.Clear
474         Exit Function
    End If
476     On Error GoTo 0
477     If Not IsArray(values) Then Exit Function
478     first = LBound(values)
479     If UBound(values) - first < 6 Then Exit Function
480     same = False
481     If UBound(values) - first >= 7 Then same = values(first + 7)
482     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
488     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
490     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
491     If found = wanted Then Exit Sub
492     mitigation = "drawing-" & what & "-set"
493     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
495     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
497     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
498     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
499     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
500     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
505     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
507     Set sheetObject = drawingInterface.GetCurrentSheet()
508     Require sheetObject, "The new drawing has no current sheet"
509     Set packageSheetObject = sheetObject
510     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
511     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
512     properties = PackageSheetProperties(sheetObject)
513     If paper >= 0 Then
514         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
515         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
516         If CLng(properties(0)) <> paper Then
517             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
520             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
521             properties = PackageSheetProperties(sheetObject)
522             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
523             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
524             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
527     If Not IsEmpty(properties) Then
528         packageSheetW = CDbl(properties(5))
529         packageSheetH = CDbl(properties(6))
    End If
531     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
533     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
534     packageRatioN = numerator
535     packageRatioD = denominator
536     properties = PackageSheetProperties(sheetObject)
537     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
539         RecordMitigation "drawing-sheet-scale-from-views", True, True
540         packageScalePending = True
541         text = "unknown"
    Else
543         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
544         text = CStr(CBool(properties(4)))
    End If
546     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
552     wanted = packageRatioN / packageRatioD
553     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
555     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
557         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
559         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
561         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
563         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
564         If ownD = 0 Then
565             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
567             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
570     If packageScalePending Then
571         packageScalePending = False
572         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
579     doc.ClearSelection2 True
580     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
582     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
583     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
585     doc.ClearSelection2 True
586     PackageCheckScale created, what, ownN, ownD
587     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
592     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
594     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
596     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
598     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
600     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
601     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
603     doc.ClearSelection2 True
604     PackageCheckScale created, what, 0#, 0#
605     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
610     On Error Resume Next
611     PackageViewAxis = ViewDrop(view)
612     If Err.Number <> 0 Then
613         PackageViewAxis = -1
614         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
619     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
624     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
626     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
628     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
630     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
632     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
639     matrix = view.ModelToViewTransform.ArrayData
640     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
644     If PackageViewAxis(view) <> axisIndex Then Exit Function
645     If signValue <> 0 Then
646         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
648     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
653     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
654     found = PackageViewAxis(created)
655     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
658     matrix = created.ModelToViewTransform.ArrayData
659     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
660     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
661     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
662     Set packageViews("base") = created
663     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
665     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
670     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
671     found = PackageViewAxis(created)
672     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
674         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
676         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
677         PackageDeleteView created
678         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
679         found = PackageViewAxis(created)
680         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
681         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
683     Set packageViews(direction) = created
684     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
686     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
691     If numerator * packageRatioD <> denominator * packageRatioN Then
692         ownN = numerator
693         ownD = denominator
    End If
695     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
697     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
698     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
699     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
701     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
707     On Error Resume Next
708     Set PackageTryPlan = DimensionPlan(records, first, second)
709     failureNumber = Err.Number
710     failure = Err.Description
711     Err.Clear
712     On Error GoTo 0
713     If failureNumber <> 0 Then
714         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
715         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
723     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
725         If plan(k).Exists("rung") Then
726             PackageRung = plan(k)("rung")
727             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
735     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
737     Set display = view.GetFirstDisplayDimension5()
738     Do While Not display Is Nothing
739         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
741         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
744     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
745     failure = Err.Number
746     Err.Clear
747     On Error GoTo 0
748     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long
754     index = packageDimCount
755     packageDimCount = packageDimCount + 1
756     If index = 0 Then
757         ReDim packageValues(0)
    Else
759         ReDim Preserve packageValues(index)
    End If
761     packageValues(index) = valueMm
762     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
763     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
764     labels = Split(packageOrder, ",")
765     For k = 0 To UBound(labels)
766         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
768         If Not packageRecords.Exists(key) Then
769             Set activeView = packageViews(key)
770             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName)
771             packageDrops(key) = drop
772             packageSpaces(key) = spaceName
        End If
774         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
775         If Not plan Is Nothing Then
776             chosen = key
777             Exit For
        End If
    Next k
780     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
781     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
783     outline = activeView.GetOutline()
784     rung = PackageRung(plan)
785     If Len(rung) > 0 Then RecordMitigation rung, True, True
786     On Error Resume Next
787     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
788     failureNumber = Err.Number
789     failure = Err.Description
790     Err.Clear
791     On Error GoTo 0
792     If failureNumber <> 0 Then
793         found = InStr(1, failure, "measured ", vbTextCompare)
794         If rung = "drawing-dimension-edge-on-circles" And found > 0 Then
795             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, InStr(found, failure, " mm, not", vbTextCompare) - found - 9) & " mm, not centre to centre (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
797         Err.Raise failureNumber, , failure
    End If
799     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
800     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (centre, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
804         For k = 1 To plan.Count
805             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
808         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
809         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
812     For k = 0 To plan.Count - 1
813         If k > 0 Then text = text & " + "
814         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
817     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
824     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
825     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
826     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
827     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
828     For a = 0 To 1
829         For b = 0 To 1
830             For c = 0 To 1
831                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
832                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
836     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box centre at the centre of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
842     first = LBound(matrix)
843     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
844     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
845     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
857     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
859     matrix = source.ModelToViewTransform.ArrayData
860     For i = 0 To 2
861         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
864     outline = source.GetOutline()
865     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
866     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
867     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
868     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
869     If PackageBoxFits(matrix, outline) Then
870         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model metres to sheet metres (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box centre at the centre of the outline.
874         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
876         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
877         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
878         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
879         matrix = fitted
880         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
882     For side = 0 To 1
883         For i = 0 To 2
884             point(i) = middle(i)
        Next i
886         point(cutAxis) = coordinate * 0.001
887         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
888         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
890     If vertical Then
891         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
892         firstX = endPoint(0)(0)
893         secondX = endPoint(0)(0)
894         firstY = bottomEdge - SECTION_MARGIN
895         secondY = topEdge + SECTION_MARGIN
    Else
897         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
898         firstX = leftEdge - SECTION_MARGIN
899         secondX = rightEdge + SECTION_MARGIN
900         firstY = endPoint(0)(1)
901         secondY = endPoint(0)(1)
    End If
903     placeX = fractionX * packageSheetW
904     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
906     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
908     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
910     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
912     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
913     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
915     readText = ""
916     On Error Resume Next
917     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
919     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
921     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
923     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
924     If Err.Number <> 0 Then
925         readText = ""
926         Err.Clear
    End If
928     On Error GoTo 0
929     If Len(readText) = 0 Then
930         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
932         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
935     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
937         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
939         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
941         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
943         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
944         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
947     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
948     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
950     doc.ClearSelection2 True
951     PackageCheckScale created, "section", 0#, 0#
952     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
954     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
956     Set sectionData = created.GetSection()
957     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
959     labelText = CStr(sectionData.GetLabel())
960     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
961     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
963     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
969     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
970     If Len(listing) = 0 Then listing = "no dimensions"
971     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
977     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
979     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
981     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
983     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
984         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
986     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
992     shown = False
993     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
995     Set titleBlock = packageSheetObject.TitleBlock
996     If Err.Number <> 0 Then
997         Err.Clear
998         Set titleBlock = Nothing
    End If
1000     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1002         notes = titleBlock.GetNotes()
1003         If Err.Number <> 0 Then
1004             Err.Clear
1005             notes = Empty
        End If
    End If
1008     On Error GoTo 0
1009     If Not titleBlock Is Nothing Then
1010         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1012         For Each key In packageTitle.Keys
1013             found = False
1014             If IsArray(notes) Then
1015                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1017                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1020             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1024     For Each key In packageTitle.Keys
1025         If Len(names) > 0 Then names = names & ", "
1026         names = names & CStr(key)
    Next key
1028     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1030         RecordMitigation "title-block-property-only", True, True
1031         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1032         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1034         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1039     PackageCount = 9
End Function

Private Function PackageId(ByVal index As Long) As String
1043     Select Case index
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
1057     Select Case index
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
1072     Select Case index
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
1086     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1091     Select Case index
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
1105     Select Case index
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
1119     PackageStart "F04a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1120     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1121     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1122     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1123     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1124     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1125     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1126     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1127     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1128     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1129     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1130     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1134     PackageProperty "Title", "F04a drawing"
1135     PackageProperty "DrawnBy", "Fixture Builder"
1136     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1140     PackageStart "D04a", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1141     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1142     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1143     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1144     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1145     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1146     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1147     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1148     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1149     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1150     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1154     PackageProperty "Title", "D04a drawing"
1155     PackageProperty "DrawnBy", "Fixture Builder"
1156     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1160     PackageStart "D06a", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1161     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1162     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1163     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1164     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1165     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1166     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1167     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1168     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1169     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1170     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1171     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1175     PackageProperty "Title", "D06a drawing"
1176     PackageProperty "DrawnBy", "Fixture Builder"
1177     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1181     PackageStart "P03a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1182     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1183     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1184     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1185     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1186     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1187     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1188     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1189     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1190     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1191     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1192     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1196     PackageProperty "Title", "P03a drawing"
1197     PackageProperty "DrawnBy", "Fixture Builder"
1198     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1202     PackageStart "P03b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1203     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1204     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1205     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1206     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1207     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1208     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1209     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1210     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1211     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1212     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1213     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1217     PackageProperty "Title", "P03b drawing"
1218     PackageProperty "DrawnBy", "Fixture Builder"
1219     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1223     PackageStart "P07a", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1224     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1225     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1226     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1227     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1228     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1229     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1230     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1231     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1232     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1233     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1234     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1235     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1239     PackageProperty "Title", "P07a drawing"
1240     PackageProperty "DrawnBy", "Fixture Builder"
1241     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1245     PackageStart "P08a", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1246     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1247     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1248     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1249     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1250     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1251     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1252     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1253     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1254     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1255     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1259     PackageProperty "Title", "P08a drawing"
1260     PackageProperty "DrawnBy", "Fixture Builder"
1261     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1265     PackageStart "P06a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1266     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1267     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1268     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1269     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1270     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1271     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1272     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1273     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1274     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1275     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1276     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1280     PackageProperty "Title", "P06a drawing"
1281     PackageProperty "DrawnBy", "Fixture Builder"
1282     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1286     PackageStart "P06b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1287     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1288     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1289     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1290     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1291     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1292     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1293     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1294     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1295     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1296     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1297     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1301     PackageProperty "Title", "P06b drawing"
1302     PackageProperty "DrawnBy", "Fixture Builder"
1303     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
1307     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
1313     On Error Resume Next
1314     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
1316     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
1318     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
1319     If Err.Number <> 0 Then ZipReady = False
1320     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
1326     On Error Resume Next
1327     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipErrorHead FileExists"
1329     If fs.FileExists(errorFile) Then
    stepLabel = currentIdentity & ": ZipErrorHead OpenTextFile"
1331         Set stream = fs.OpenTextFile(errorFile, 1)
    stepLabel = currentIdentity & ": ZipErrorHead ReadAll"
1333         text = stream.ReadAll
    stepLabel = currentIdentity & ": ZipErrorHead Close"
1335         stream.Close
    End If
1337     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
1338     If Len(text) > 300 Then text = Left$(text, 300)
1339     If Len(text) = 0 Then text = "no error text"
1340     ZipErrorHead = PrivacyScrub(text)
1341     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
1347     On Error Resume Next
1348     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1350     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1352     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
1353     Err.Clear
End Sub

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
1360     ZipRemoveOld folder
1361     quotedFolder = Replace(folder, "'", "''")
1362     quotedZip = Replace(folder & ".zip", "'", "''")
1363     quotedError = Replace(errorFile, "'", "''")
1364     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
1368     code = CreateObject("WScript.Shell").Run(command, 0, True)
1369     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
1371     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
1379     On Error GoTo Failed
1380     zipPath = folder & ".zip"
1381     Set fs = CreateObject("Scripting.FileSystemObject")
1382     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
1384     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
1386     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
1388     stream.Close
1389     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1391     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1393     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1395     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
1397     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
1398     started = Now
1399     lastSize = -1
1400     Do While DateDiff("s", started, Now) < 120
1401         pause = Timer + 0.25
1402         Do While Timer >= pause - 0.25 And Timer < pause
1403             DoEvents
        Loop
1405         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
1407         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
1409         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
1411             Set innerSpace = zipSpace.Items.Item(0).GetFolder
1412             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
1414                 If innerSpace.Items.Count >= wanted And size > 22 Then
1415                     If size = lastSize Then steady = steady + 1 Else steady = 0
1416                     If steady >= 8 Then
1417                         complete = True
1418                         Exit Do
                    End If
                End If
            End If
        End If
1423         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
1426     ZipWithShell = complete And ZipReady(zipPath)
1427     Exit Function
Failed:
1429     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
1435     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
1437         If mitigations.Exists(CStr(itemName)) Then
1438             If Len(text) > 0 Then text = text & " "
1439             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1442     ZipMitigationLine = "mitigations: " & text
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String
1451     zipPath = folder & ".zip"
1452     errorFile = folder & "-zip-error.txt"
1453     On Error Resume Next
1454     ZipRemoveOld folder
1455     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
1456     Err.Clear
1457     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
1458     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
1460     app.CloseAllDocuments True
1461     Err.Clear
1462     If ZipPowerShell(folder, errorFile) Then
1463         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
1464         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
1465         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
1466         MakeZip = True: Exit Function
    End If
1468     Err.Clear
1469     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
1470     RecordMitigation "zip-shell-application", True, True
1471     If ZipWithShell(folder) Then
1472         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
1473         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
1474         MakeZip = True
    Else
1476         Err.Clear
1477         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
1479     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
1484     needle = """status"":" & Quote(status) & ",""error"""
1485     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
1491     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
1492     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
1497     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
1499     TryTopologySelect = topology.Select4(appendSelection, data)
1500     Exit Function
Failed:
1502     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
1507     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
1508     mitigations(itemName) = mitigations(itemName) + 1
1509     If primaryFailed Then
1510         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
1511         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
1512         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
1518     For Each itemName In mitigations.Keys
1519         If Len(entries) > 0 Then entries = entries & " "
1520         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
1521         If primaryFailures.Exists(itemName) Then
1522             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1525     If Len(entries) = 0 Then entries = "none"
1526     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
1531     For Each itemName In mitigations.Keys
1532         If Len(entries) > 0 Then entries = entries & ","
1533         counts = "{""count"":" & CStr(mitigations(itemName))
1534         If primaryFailures.Exists(itemName) Then
1535             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
1537         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
1539     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
1544     Set fs = CreateObject("Scripting.FileSystemObject")
1545     If Len(tried) > 0 Then tried = tried & "; "
1546     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
1548     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
1555     Set fs = CreateObject("Scripting.FileSystemObject")
1556     Select Case kind
        Case "part"
1558             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
1560             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
1562             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1564     If Len(override) > 0 Then
1565         candidate = TryTemplate(override, tried)
1566         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1569     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1570     If Len(defaultTemplate) > 0 Then
1571         candidate = TryTemplate(defaultTemplate, tried)
1572         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1575     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
1577     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1579     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1581     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1583     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1585     extension = fs.GetExtensionName(filename)
1586     For Each folder In Split(folders, ";")
1587         folder = Trim$(CStr(folder))
1588         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1590             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1591             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1593             match = fs.BuildPath(folder, "*." & extension)
1594             If Len(tried) > 0 Then tried = tried & "; "
1595             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
1597             If fs.FolderExists(folder) Then
1598                 match = Dir$(match)
1599                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1601                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1602                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1603                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1608     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1612     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
1618     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1619     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
1620     RecordReadback
End Sub

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
1626     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
1628     value = CStr(doc.SummaryInfo(field))
1629     If Err.Number <> 0 Then
1630         Err.Clear
1631         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
1633         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
1635         result = NEUTRAL_VALUE
    Else
1637         result = "set by SolidWorks (redacted)"
    End If
1639     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
1644     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
1650     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
1655     For field = 2 To 5
1656         status = SummaryStatus(field)
1657         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1666     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1668     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1670     doc.SummaryInfo(4) = ""
1671     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
1673     doc.SummaryInfo(5) = NEUTRAL_VALUE
1674     Err.Clear
1675     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
1677     Set manager = doc.Extension.CustomPropertyManager("")
1678     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
1680         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
1682         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
1685     configs = doc.GetConfigurationNames()
1686     If Not IsEmpty(configs) Then
1687         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
1689             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
1690             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
1692                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
1694                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
1702     text = Replace(text, "\", "\\")
1703     text = Replace(text, Chr$(34), "\" & Chr$(34))
1704     text = Replace(text, vbCr, "\r")
1705     text = Replace(text, vbLf, "\n")
1706     text = Replace(text, vbTab, "\t")
1707     For code = 0 To 31
1708         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
1710     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
1715     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
1716     Set regex = CreateObject("VBScript.RegExp")
1717     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
1719     regex.Pattern = "[A-Za-z]:[\\/][^\s""']*"
1720     text = regex.Replace(text, "<path>")
1721     regex.Pattern = "\\\\[^\s""']+"
1722     text = regex.Replace(text, "<path>")
1723     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
1724     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
1729     Set stream = CreateObject("ADODB.Stream")
1730     stream.Type = 2
1731     stream.Charset = "utf-8"
1732     stream.Open
1733     stream.WriteText text
1734     stream.Position = 0
1735     stream.Type = 1
1736     stream.Position = 3
1737     Set binaryStream = CreateObject("ADODB.Stream")
1738     binaryStream.Type = 1
1739     binaryStream.Open
1740     stream.CopyTo binaryStream
1741     binaryStream.SaveToFile path, 2
1742     binaryStream.Close
1743     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
1749     If Not replayingPicks Then RememberPick entity, appendSelection, mark
1750     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
1752     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
1754     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
1757     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
1759     If TypeOf entity Is SldWorks.SketchSegment Then
1760         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
1762         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
1764         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
1768         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
1769         selected = TryTopologySelect(topology, appendSelection, data)
1770         afterSelect = before
1771         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
1773             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
1774             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
1775             If Select4Grew(appendSelection, before, afterSelect) Then
1776                 RecordMitigation "select4-false-but-selected", True
1777                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
1778                 selected = True
            End If
        End If
1781         If Not selected Then
1782             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
1784             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
1785                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
1787             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
1794     If Not appendSelection Then pickCount = 0
1795     If pickCount < 0 Then Exit Sub
1796     If pickCount > 3 Then
1797         pickCount = -1
1798         Exit Sub
    End If
1800     Set pickEntities(pickCount) = entity
1801     pickAppends(pickCount) = appendSelection
1802     pickMarks(pickCount) = mark
1803     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
1809     If appendSelection Then
1810         Select4Grew = (after = before + 1)
    Else
1812         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
1821     If Not appendSelection Then Exit Function
1822     RecordMitigation "multiselect2-append-count", True
1823     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
1824     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1825     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
1826     If after <> before + 1 Then Exit Function
1827     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
1828     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
1834     If Not IsArray(matrix) Then Exit Function
1835     first = LBound(matrix)
1836     If UBound(matrix) - first < 12 Then Exit Function
1837     For i = 0 To 12
1838         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1840     For i = 0 To 2
1841         For j = 0 To 2
1842             dot = 0#
1843             For k = 0 To 2
1844                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1846             expected = 0#
1847             If i = j Then expected = 1#
1848             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1851     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1857     first = LBound(matrix)
1858     scaleFactor = CDbl(matrix(first + 12))
1859     For j = 0 To 2
1860         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1862     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1867     For i = LBound(values) To UBound(values)
1868         If i > LBound(values) Then text = text & ","
1869         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1871     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
1875     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
1885     matrix = view.ModelToViewTransform.ArrayData
1886     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
1887     first = LBound(matrix)
1888     For i = 0 To 5
1889         ones = 0
1890         zeros = 0
1891         For j = 0 To 2
1892             If i < 3 Then
1893                 value = CDbl(matrix(first + 3 * i + j))
            Else
1895                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
1897             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
1898             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
1900         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
1902     For i = 0 To 2
1903         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
1910     first = LBound(matrix)
1911     For j = 0 To 2
1912         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
1914     For i = 0 To 2
1915         For j = 0 To 2
1916             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
1919     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
1925     first = LBound(matrix)
1926     For i = 0 To 2
1927         For j = 0 To 2
1928             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
1931     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
1935     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
1943     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
1948     For i = 0 To 2
1949         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
1951     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
1957     stored = record(key)
1958     If convert = 0 Then
1959         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
1961         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
1972     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
1974     matrix = view.ModelToViewTransform.ArrayData
1975     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
1977     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
1978     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
1979     Set found = New Collection
1980     For Each entity In raw
    stepLabel = currentIdentity & ": DrawingEdges GetCurve"
1982         Set curve = entity.GetCurve()
1983         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": DrawingEdges IsLine"
1985             If curve.IsLine() Then
1986                 Set record = CreateObject("Scripting.Dictionary")
1987                 record("kind") = "line"
1988                 Set record("entity") = entity
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
1990                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
1992                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges Add"
1994                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": DrawingEdges CircleParams"
1997                 parameters = curve.CircleParams
1998                 Set record = CreateObject("Scripting.Dictionary")
1999                 record("kind") = "circle"
2000                 Set record("entity") = entity
2001                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: centre x, y, z, axis x, y, z, radius.
2003                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
2004                 record("radius") = CDbl(parameters(6))
2005                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": DrawingEdges Add"
2007                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": DrawingEdges Count"
2012     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2013     chosen = -1
2014     For convert = 0 To 1
2015         ok = True
2016         For Each record In found
2017             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2018             If record("kind") = "line" Then
2019                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2022         If ok Then
2023             chosen = convert
2024             Exit For
        End If
    Next convert
2027     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2028     spaceName = IIf(chosen = 0, "model", "view")
2029     For Each record In found
2030         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2031         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
2032         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its centre, 2 x radius long.
2035             axis = record("axis")
2036             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
2038             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
2039             If Abs(size - 1#) > 0.000001 Then
2040                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
2042                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
2044                 record("faceOn") = 0
            Else
2046                 record("faceOn") = -1
            End If
2048             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
2051     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2057     For Each record In records
2058         If record("kind") = "line" Then
2059             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2060                 Set PlanSingle = record
2061                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
2070     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
2072     For Each key In record.Keys
2073         If IsObject(record(key)) Then
2074             Set copy(key) = record(key)
        Else
2076             copy(key) = record(key)
        End If
    Next key
2079     copy("rung") = rung
2080     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
2086     For Each record In records
2087         If record("kind") = "circle" Then
2088             If record("faceOn") = 1 Then
2089                 centre = record("a")
2090                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
2092                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
2093                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2103     For Each record In records
2104         If record("kind") = "line" Then
2105             a = record("a")
2106             b = record("b")
2107             runX = b(0) - a(0)
2108             runY = b(1) - a(1)
2109             size = Sqr(runX * runX + runY * runY)
2110             If size > 0.000000001 Then
2111                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2112                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2113                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2114                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2115                         Set PlanLine = record
2116                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
2127     For Each record In records
2128         If record("kind") = "circle" Then
2129             If NearFlat(record("a"), point) Then
2130                 Set PlanReference = record
2131                 Exit Function
            End If
        End If
    Next record
2135     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its centre, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
2142     For Each record In records
2143         If record("kind") = "circle" Then
2144             If record("faceOn") = 0 Then
2145                 centre = record("a")
2146                 axisFlat = record("flatAxis")
2147                 runX = point(0) - centre(0)
2148                 runY = point(1) - centre(1)
2149                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
2151                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
2152                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
2163     dx = second(0) - first(0)
2164     dy = second(1) - first(1)
2165     length = Sqr(dx * dx + dy * dy)
2166     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
2167     Set lineRecord = PlanSingle(records, first, second)
2168     If Not lineRecord Is Nothing Then
2169         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2171         DimensionPlan.Add lineRecord
2172         Exit Function
    End If
2174     Set one = PlanReference(records, first, dx / length, dy / length)
2175     Set two = PlanReference(records, second, dx / length, dy / length)
2176     If Not one Is Nothing And Not two Is Nothing Then
2177         If Not one Is two Then
2178             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2180             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
2182             DimensionPlan.Add two
2183             Exit Function
        End If
    End If
2186     Set lineRecord = PlanDiameter(records, first, second, length)
2187     If Not lineRecord Is Nothing Then
2188         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2190         DimensionPlan.Add lineRecord
2191         Exit Function
    End If
2193     Set one = PlanRim(records, first, dx / length, dy / length)
2194     Set two = PlanRim(records, second, dx / length, dy / length)
2195     If one Is Nothing And two Is Nothing Then Exit Function
2196     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
2197     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
2198     If one Is Nothing Or two Is Nothing Then Exit Function
2199     If one("entity") Is two("entity") Then Exit Function
2200     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
2202     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
2204     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
2208     On Error GoTo Failed
2209     Pick entity, appendSelection, 0
2210     TryPick = True
2211     Exit Function
Failed:
2213     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
2219     For Each record In plan
2220         If Len(kinds) > 0 Then kinds = kinds & "+"
2221         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
2224     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
2226     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
2228     doc.ClearSelection2 True
2229     Set pickView = view
2230     i = 0
2231     For Each record In plan
2232         If Not TryPick(record("entity"), i > 0) Then
2233             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
2235             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
2236             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
2238         i = i + 1
    Next record
2240     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
2242     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
2244     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
2246     Set display = doc.AddDimension2(textX, textY, 0#)
2247     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
2249     Set dimensionValue = display.GetDimension2(0)
2250     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
2252     measured = dimensionValue.SystemValue / 0.001
2253     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
2255     doc.ClearSelection2 True
2256     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
2262     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
2264     Set view = drawingInterface.GetFirstView()
2265     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
2267         Set display = view.GetFirstDisplayDimension5()
2268         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
2270             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
2271             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
2273             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
2275             If seen.Exists(key) Then
2276                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
2279                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
2282             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
2285         Set view = view.GetNextView()
    Loop
2287     For i = LBound(expected) To UBound(expected)
2288         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
2290         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
2291         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
2293             seen.Remove key
        Else
2295             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
2299     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
2300     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
2307     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
2309     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
2310     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
2312     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
2313     If Err.Number = 0 Then SaveFile path
2314     failureNumber = Err.Number
2315     failure = Err.Description
2316     failingStep = stepLabel
2317     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
2319     app.SetUserPreferenceIntegerValue swDxfVersion, previous
2320     stepLabel = failingStep
2321     On Error GoTo 0
2322     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
2323     stepLabel = currentIdentity & ": DXF file check"
2324     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
2326     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
2328     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
2330     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
