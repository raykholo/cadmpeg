Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.11.25.3 (the drawings package). It opens the parts read-only and never writes into that folder.
' Privacy: the drawings go into a new folder in the builder's neutral output root (Public, Documents, FixtureBuilder), never beside a run in a personal
' folder, and the run folder it reads must itself be neutral, because a part keeps its own save path and a drawing keeps the part's. Same checks,
' notice, neutral summary fields, scrub and sweep as the builder (one text: PersonalPathReason, NoticeStep, PrivacyScrub, PrivacySweep).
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
Private sweepEmptied As String
Private sweepEmptiedCount As Long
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
    Dim folder As String, target As String, outName As String, runFolder As String, i As Long, attempt As Long
    Dim fs As Object, oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
    Dim finishText As String, zipMade As Boolean
    Dim noticeNote As String, sweepNotes As String, zipError As String, swept As Boolean
105     On Error GoTo Fatal
106     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
109     target = PackageOutputRoot()
110     finalMessage = PersonalPathReason(target)
111     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
113     Set app = Application.SldWorks
114     Set fs = CreateObject("Scripting.FileSystemObject")
115     runFolder = PackageNewestRun(target)
116     If Not IsUnattended() Then
117         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
119     runFolder = Trim$(runFolder)
120     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
121         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
123     If Len(runFolder) = 0 Then
124         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
125         Exit Sub
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run made in a personal folder would put that path into every drawing.
128     finalMessage = PackageRunFolderReason(runFolder)
129     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
131     If Not fs.FolderExists(runFolder) Then
132         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
133         GoTo Cleanup
    End If
135     finalMessage = PackageTemplateRefusal()
136     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
138     noticeNote = NoticeStep(False)
139     If Len(noticeNote) = 0 Then
140         finalMessage = "Cancelled at the user name notice. Nothing was drawn."
141         GoTo Cleanup
    End If
143     For i = 2 To 5
144         rbStatus(i) = ""
    Next i
146     sweepEmptied = ""
147     sweepEmptiedCount = 0
148     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
150     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
151     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
153     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
155     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
156     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
158     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
160     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
161     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
163     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
165     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
166     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
168     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
170     revision = app.RevisionNumber()
171     pieces = Split(revision, ".")
172     swMajor = CLng(pieces(0))
173     version = CStr(CLng(pieces(0)) + 1992)
174     build = "0"
175     If UBound(pieces) > 0 Then
176         build = pieces(1)
177         For i = 2 To UBound(pieces)
178             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
182     EnsureFolder fs, target
183     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
185     folder = fs.BuildPath(target, outName)
186     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
188     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
189         attempt = attempt + 1
190         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
192         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
195     fs.CreateFolder folder
196     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
198     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
200     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & fs.GetFileName(runFolder) & "; output folder " & outName & "; personal-path check: passed (output folder and run folder)"
201     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
202     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
203     For i = 0 To PackageCount() - 1
204         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
206     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
208     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
209     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
211     swept = True
212     sweepNotes = PrivacySweep(folder)
213     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
214     zipMade = MakeZip(folder)
215     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
217     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
218     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
219     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
221     AppendLog folder, "setup", "finish", 0, 0, finishText
222     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
225     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
226     On Error Resume Next
227     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
228     Resume Cleanup
Cleanup:
230     On Error Resume Next
231     Err.Clear
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
233     If Len(folder) > 0 And Not swept Then
234         swept = True
235         sweepNotes = PrivacySweep(folder)
236         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
238     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
240     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
241     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
242     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
244     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
245     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
246     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
248     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
249     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
250     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
252     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
253     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
254     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
256     If Len(finalMessage) > 0 Then
257         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
259         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
261             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
264             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
266         Err.Clear
267         MsgBox PrivacyScrub(finishText), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
275     rootFolder = OUTPUT_FOLDER
276     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
277     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
278     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" when the run folder is neutral, else the refusal. A part keeps its own save path inside the file and a drawing references the part's path,
    ' so drawings made from a run in a personal folder would carry that path. The text never repeats the folder.
284     If Len(PersonalWhy(runFolder, True)) > 0 Then
285         PackageRunFolderReason = "This run was made in a personal folder, so its parts carry that folder's path. Run the Fixture Builder " & BUILDER_VERSION & " or later first; it saves to " & DefaultOutputRoot() & "."
    End If
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
292     On Error Resume Next
293     path = ResolveTemplate("drawing")
294     Err.Clear
295     On Error GoTo 0
296     If Len(path) > 0 Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
302     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
304     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
306     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
308         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
309             If best Is Nothing Then
310                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
312                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
317     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String
322     noun = "drawings"
323     If total = 1 Then noun = "drawing"
324     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
326     If zipMade Then
327         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
329         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
336     channel = FreeFile
337     Open folder & "\FixtureDrawings.log" For Append As #channel
338     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
341     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
350     On Error GoTo Failed
351     Set doc = Nothing
352     Set loadedDocs = Nothing
353     attemptErrorsSaved = False
354     started = Timer
355     identity = PackageId(index)
356     currentIdentity = identity
357     currentFolder = folder
358     Set mitigations = CreateObject("Scripting.Dictionary")
359     Set primaryFailures = CreateObject("Scripting.Dictionary")
360     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
361     apiInputs = "": callInputs = ""
362     stepLabel = identity & ": preflight"
363     status = "failed"
364     files = "[]"
365     Set fs = CreateObject("Scripting.FileSystemObject")
366     Select Case PackageState(index)
        Case 1
368             status = "not_scripted"
369             message = PackageReason(index)
        Case Else
371             If major < 26 Then
372                 status = "not_scripted"
373                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & ".sldprt") Then
375                 status = "skipped"
376                 message = "the part file is not in this folder"
            Else
378                 AttemptPackage index, folder
379                 status = "ok"
380                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
            End If
    End Select
383     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
386     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
387     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
388     status = "failed"
389     files = "[]"
390     Resume Finished
Finished:
392     On Error GoTo CleanupFailed
393     If status <> "ok" Then PackageRemoveFiles folder, identity
394     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
396         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
398         app.CloseDoc doc.GetTitle()
    End If
400     Set doc = Nothing
401     If Not loadedDocs Is Nothing Then
402         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
404             app.CloseDoc CStr(title)
        Next title
    End If
407     Set loadedDocs = Nothing
408     On Error GoTo ReportFailed
409     elapsed = Timer - started
410     If elapsed < 0 Then elapsed = elapsed + 86400#
411     PackageRow identity, status, message, files, version, build, elapsed
412     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
413     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
416     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
417     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
418     status = "failed"
419     files = "[]"
420     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
423     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
428     priorRows = resultRows
429     If Len(priorRows) > 0 Then priorRows = priorRows & ","
430     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
434     resultRows = priorRows & resultRow
435     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Sub PackageRemoveFiles(ByVal folder As String, ByVal identity As String)
    ' A drawing that did not finish leaves no half-made file behind.
    Dim fs As Object, extension As Variant, path As String
441     Set fs = CreateObject("Scripting.FileSystemObject")
442     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
444         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
446         If fs.FileExists(path) Then fs.DeleteFile path
    Next extension
End Sub

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
455     identity = currentIdentity
456     Set loadedDocs = New Collection
457     Set fs = CreateObject("Scripting.FileSystemObject")
458     template = ResolveTemplate("drawing")
459     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
461     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
462     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
463     Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": AttemptPackage Add"
465     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
467     Set doc = app.NewDocument(template, 0, 0#, 0#)
468     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
470     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
472     attemptOldErrors = doc.ShowFeatureErrorDialog
473     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
475     doc.ShowFeatureErrorDialog = False
476     BuildPackage index
477     PackageFinish
478     BlankProperties
479     BuildPackageTitle index
480     native = identity & ".slddrw"
481     pdfFile = identity & ".pdf"
482     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
484     SaveFile fs.BuildPath(folder, native)
485     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
487     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
489     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
490     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
492     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
497     stepLabel = currentIdentity & ": " & kind & " file check"
498     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
500     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
502     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
504     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partId As String, ByVal lowMm As Variant, ByVal highMm As Variant)
508     packagePart = packageFolder & "\" & partId & ".sldprt"
509     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
510     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
511     Set packageViews = CreateObject("Scripting.Dictionary")
512     Set packageRecords = CreateObject("Scripting.Dictionary")
513     Set packageDrops = CreateObject("Scripting.Dictionary")
514     Set packageSpaces = CreateObject("Scripting.Dictionary")
515     Set packageTitle = CreateObject("Scripting.Dictionary")
516     packageOrder = ""
517     packageDimCount = 0
518     packageRatioN = 1#
519     packageRatioD = 1#
520     packageSheetW = 0.297
521     packageSheetH = 0.21
522     packageScalePending = False
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
529     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
531     values = sheetObject.GetProperties2()
532     If Err.Number <> 0 Then
533         Err.Clear
534         Exit Function
    End If
536     On Error GoTo 0
537     If Not IsArray(values) Then Exit Function
538     first = LBound(values)
539     If UBound(values) - first < 6 Then Exit Function
540     same = False
541     If UBound(values) - first >= 7 Then same = values(first + 7)
542     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
548     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
550     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
551     If found = wanted Then Exit Sub
552     mitigation = "drawing-" & what & "-set"
553     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
555     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
557     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
558     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
559     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
560     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
565     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
567     Set sheetObject = drawingInterface.GetCurrentSheet()
568     Require sheetObject, "The new drawing has no current sheet"
569     Set packageSheetObject = sheetObject
570     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
571     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
572     properties = PackageSheetProperties(sheetObject)
573     If paper >= 0 Then
574         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
575         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
576         If CLng(properties(0)) <> paper Then
577             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
580             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
581             properties = PackageSheetProperties(sheetObject)
582             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
583             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
584             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
587     If Not IsEmpty(properties) Then
588         packageSheetW = CDbl(properties(5))
589         packageSheetH = CDbl(properties(6))
    End If
591     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
593     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
594     packageRatioN = numerator
595     packageRatioD = denominator
596     properties = PackageSheetProperties(sheetObject)
597     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
599         RecordMitigation "drawing-sheet-scale-from-views", True, True
600         packageScalePending = True
601         text = "unknown"
    Else
603         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
604         text = CStr(CBool(properties(4)))
    End If
606     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
612     wanted = packageRatioN / packageRatioD
613     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
615     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
617         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
619         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
621         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
623         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
624         If ownD = 0 Then
625             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
627             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
630     If packageScalePending Then
631         packageScalePending = False
632         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
639     doc.ClearSelection2 True
640     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
642     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
643     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
645     doc.ClearSelection2 True
646     PackageCheckScale created, what, ownN, ownD
647     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
652     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
656     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
658     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
660     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
661     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
663     doc.ClearSelection2 True
664     PackageCheckScale created, what, 0#, 0#
665     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
670     On Error Resume Next
671     PackageViewAxis = ViewDrop(view)
672     If Err.Number <> 0 Then
673         PackageViewAxis = -1
674         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
679     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
684     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
686     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
688     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
690     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
692     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
699     matrix = view.ModelToViewTransform.ArrayData
700     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
704     If PackageViewAxis(view) <> axisIndex Then Exit Function
705     If signValue <> 0 Then
706         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
708     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
713     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
714     found = PackageViewAxis(created)
715     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
718     matrix = created.ModelToViewTransform.ArrayData
719     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
720     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
721     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
722     Set packageViews("base") = created
723     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
725     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
730     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
731     found = PackageViewAxis(created)
732     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
734         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
736         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
737         PackageDeleteView created
738         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
739         found = PackageViewAxis(created)
740         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
741         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
743     Set packageViews(direction) = created
744     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
746     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
751     If numerator * packageRatioD <> denominator * packageRatioN Then
752         ownN = numerator
753         ownD = denominator
    End If
755     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
757     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
758     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
759     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
761     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
767     On Error Resume Next
768     Set PackageTryPlan = DimensionPlan(records, first, second)
769     failureNumber = Err.Number
770     failure = Err.Description
771     Err.Clear
772     On Error GoTo 0
773     If failureNumber <> 0 Then
774         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
775         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
783     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
785         If plan(k).Exists("rung") Then
786             PackageRung = plan(k)("rung")
787             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
795     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
797     Set display = view.GetFirstDisplayDimension5()
798     Do While Not display Is Nothing
799         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
801         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
804     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
805     failure = Err.Number
806     Err.Clear
807     On Error GoTo 0
808     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long
814     index = packageDimCount
815     packageDimCount = packageDimCount + 1
816     If index = 0 Then
817         ReDim packageValues(0)
    Else
819         ReDim Preserve packageValues(index)
    End If
821     packageValues(index) = valueMm
822     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
823     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
824     labels = Split(packageOrder, ",")
825     For k = 0 To UBound(labels)
826         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
828         If Not packageRecords.Exists(key) Then
829             Set activeView = packageViews(key)
830             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName)
831             packageDrops(key) = drop
832             packageSpaces(key) = spaceName
        End If
834         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
835         If Not plan Is Nothing Then
836             chosen = key
837             Exit For
        End If
    Next k
840     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
841     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
843     outline = activeView.GetOutline()
844     rung = PackageRung(plan)
845     If Len(rung) > 0 Then RecordMitigation rung, True, True
846     On Error Resume Next
847     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
848     failureNumber = Err.Number
849     failure = Err.Description
850     Err.Clear
851     On Error GoTo 0
852     If failureNumber <> 0 Then
853         found = InStr(1, failure, "measured ", vbTextCompare)
854         If rung = "drawing-dimension-edge-on-circles" And found > 0 Then
855             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, InStr(found, failure, " mm, not", vbTextCompare) - found - 9) & " mm, not centre to centre (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
857         Err.Raise failureNumber, , failure
    End If
859     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
860     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (centre, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
864         For k = 1 To plan.Count
865             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
868         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
869         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
872     For k = 0 To plan.Count - 1
873         If k > 0 Then text = text & " + "
874         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
877     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
884     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
885     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
886     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
887     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
888     For a = 0 To 1
889         For b = 0 To 1
890             For c = 0 To 1
891                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
892                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
896     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box centre at the centre of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
902     first = LBound(matrix)
903     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
904     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
905     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
917     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
919     matrix = source.ModelToViewTransform.ArrayData
920     For i = 0 To 2
921         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
924     outline = source.GetOutline()
925     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
926     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
927     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
928     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
929     If PackageBoxFits(matrix, outline) Then
930         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model metres to sheet metres (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box centre at the centre of the outline.
934         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
936         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
937         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
938         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
939         matrix = fitted
940         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
942     For side = 0 To 1
943         For i = 0 To 2
944             point(i) = middle(i)
        Next i
946         point(cutAxis) = coordinate * 0.001
947         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
948         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
950     If vertical Then
951         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
952         firstX = endPoint(0)(0)
953         secondX = endPoint(0)(0)
954         firstY = bottomEdge - SECTION_MARGIN
955         secondY = topEdge + SECTION_MARGIN
    Else
957         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
958         firstX = leftEdge - SECTION_MARGIN
959         secondX = rightEdge + SECTION_MARGIN
960         firstY = endPoint(0)(1)
961         secondY = endPoint(0)(1)
    End If
963     placeX = fractionX * packageSheetW
964     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
966     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
968     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
970     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
972     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
973     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
975     readText = ""
976     On Error Resume Next
977     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
979     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
981     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
983     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
984     If Err.Number <> 0 Then
985         readText = ""
986         Err.Clear
    End If
988     On Error GoTo 0
989     If Len(readText) = 0 Then
990         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
992         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
995     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
997         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
999         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
1001         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1003         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1004         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
1007     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1008     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1010     doc.ClearSelection2 True
1011     PackageCheckScale created, "section", 0#, 0#
1012     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
1014     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
1016     Set sectionData = created.GetSection()
1017     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
1019     labelText = CStr(sectionData.GetLabel())
1020     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1021     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
1023     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1029     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1030     If Len(listing) = 0 Then listing = "no dimensions"
1031     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1037     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
1039     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
1041     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
1043     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1044         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1046     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1052     shown = False
1053     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
1055     Set titleBlock = packageSheetObject.TitleBlock
1056     If Err.Number <> 0 Then
1057         Err.Clear
1058         Set titleBlock = Nothing
    End If
1060     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1062         notes = titleBlock.GetNotes()
1063         If Err.Number <> 0 Then
1064             Err.Clear
1065             notes = Empty
        End If
    End If
1068     On Error GoTo 0
1069     If Not titleBlock Is Nothing Then
1070         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1072         For Each key In packageTitle.Keys
1073             found = False
1074             If IsArray(notes) Then
1075                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1077                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1080             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1084     For Each key In packageTitle.Keys
1085         If Len(names) > 0 Then names = names & ", "
1086         names = names & CStr(key)
    Next key
1088     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1090         RecordMitigation "title-block-property-only", True, True
1091         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1092         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1094         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1099     PackageCount = 9
End Function

Private Function PackageId(ByVal index As Long) As String
1103     Select Case index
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
1117     Select Case index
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
1132     Select Case index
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
1146     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1151     Select Case index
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
1165     Select Case index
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
1179     PackageStart "F04a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1180     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1181     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1182     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1183     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1184     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1185     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1186     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1187     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1188     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1189     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1190     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1194     PackageProperty "Title", "F04a drawing"
1195     PackageProperty "DrawnBy", "Fixture Builder"
1196     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1200     PackageStart "D04a", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1201     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1202     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1203     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1204     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1205     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1206     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1207     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1208     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1209     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1210     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1214     PackageProperty "Title", "D04a drawing"
1215     PackageProperty "DrawnBy", "Fixture Builder"
1216     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1220     PackageStart "D06a", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1221     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1222     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1223     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1224     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1225     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1226     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1227     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1228     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1229     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1230     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1231     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1235     PackageProperty "Title", "D06a drawing"
1236     PackageProperty "DrawnBy", "Fixture Builder"
1237     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1241     PackageStart "P03a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1242     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1243     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1244     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1245     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1246     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1247     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1248     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1249     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1250     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1251     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1252     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1256     PackageProperty "Title", "P03a drawing"
1257     PackageProperty "DrawnBy", "Fixture Builder"
1258     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1262     PackageStart "P03b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1263     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1264     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1265     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1266     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1267     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1268     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1269     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1270     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1271     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1272     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1273     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1277     PackageProperty "Title", "P03b drawing"
1278     PackageProperty "DrawnBy", "Fixture Builder"
1279     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1283     PackageStart "P07a", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1284     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1285     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1286     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1287     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1288     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1289     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1290     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1291     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1292     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1293     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1294     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1295     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1299     PackageProperty "Title", "P07a drawing"
1300     PackageProperty "DrawnBy", "Fixture Builder"
1301     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1305     PackageStart "P08a", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1306     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1307     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1308     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1309     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1310     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1311     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1312     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1313     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1314     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1315     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1319     PackageProperty "Title", "P08a drawing"
1320     PackageProperty "DrawnBy", "Fixture Builder"
1321     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1325     PackageStart "P06a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1326     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1327     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1328     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1329     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1330     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1331     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1332     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1333     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1334     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1335     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1336     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1340     PackageProperty "Title", "P06a drawing"
1341     PackageProperty "DrawnBy", "Fixture Builder"
1342     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1346     PackageStart "P06b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1347     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1348     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1349     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1350     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1351     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1352     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1353     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1354     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1355     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1356     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1357     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1361     PackageProperty "Title", "P06b drawing"
1362     PackageProperty "DrawnBy", "Fixture Builder"
1363     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
1367     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
1373     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
1375     parent = fs.GetParentFolderName(path)
1376     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
1378     fs.CreateFolder path
End Sub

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
1392     On Error Resume Next
1393     If variable = "MYDOCUMENTS" Then
    stepLabel = currentIdentity & ": EnvText SpecialFolders"
1395         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
    stepLabel = currentIdentity & ": EnvText ExpandEnvironmentStrings"
1398         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
1399         If value = "%" & variable & "%" Then value = ""
    End If
1401     If Err.Number <> 0 Then value = ""
1402     Err.Clear
1403     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
1408     pub = Replace(EnvText("PUBLIC"), "/", "\")
1409     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
1410         pub = Left$(pub, Len(pub) - 1)
    Loop
1412     If Len(pub) = 0 Then
1413         result = "C:\FixtureBuilder"
    Else
1415         result = pub & "\Documents\FixtureBuilder"
    End If
1417     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
1421     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. These files stay private unless you choose CC0; to avoid this, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
1429     inside = (Len(user) >= 3)
1430     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
1431     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
1435     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
1441     If Len(needle) > 0 Then
1442         pos = InStr(1, text, needle, vbBinaryCompare)
1443         Do While pos > 0 And Not found
1444             before = ""
1445             after = ""
1446             If pos > 1 Then before = Mid$(text, pos - 1, 1)
1447             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
1448             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
1449             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
1452     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
1457     If Len(needle) > 0 Then hit = (part = needle)
1458     If Len(needle) > 0 And Not hit Then
1459         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
1461     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
1466     p = LCase$(Replace(Trim$(path), "/", "\"))
1467     Do While Len(p) > 0 And Right$(p, 1) = "\"
1468         p = Left$(p, Len(p) - 1)
    Loop
1470     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
1474     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
1479     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
1480     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
1484     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
1496     p = NormalPath(path)
1497     profile = NormalPath(EnvText("USERPROFILE"))
1498     names(0) = LCase$(EnvText("USERNAME"))
1499     names(1) = LeafOf(profile)
1500     machines(0) = LCase$(EnvText("COMPUTERNAME"))
1501     machines(1) = LCase$(EnvText("USERDOMAIN"))
1502     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
1503     roots(0) = NormalPath(EnvText("OneDrive"))
1504     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
1505     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
1506     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
1507     parts = Split(p, "\")
1508     If identity Then
1509         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
1511     If Len(why) = 0 And identity Then
1512         For k = 0 To 3
1513             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
1516     If Len(why) = 0 And identity Then
1517         For k = 0 To 1
1518             If Len(names(k)) > 0 Then
1519                 For i = 0 To UBound(parts)
1520                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
1525     If Len(why) = 0 And identity Then
1526         For k = 0 To 2
1527             For i = 0 To UBound(parts)
1528                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
1532     If Len(why) = 0 And identity Then
1533         For i = 0 To UBound(parts)
1534             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
1537     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
1538     If Len(why) = 0 Then
1539         For i = 0 To UBound(parts) - 1
1540             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
1543     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
1548     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
1549     If Len(why) = 0 Then
1550         PersonalPathReason = ""
    Else
1552         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
1558     why = PersonalWhy(path, True)
1559     If Len(why) = 0 Then
1560         PersonalTemplateReason = ""
    Else
1562         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
1570     For i = 1 To Len(text)
1571         ch = Mid$(text, i, 1)
1572         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
1573         result = result & ch
    Next i
1575     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
1580     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
1586     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
1592     result = text
1593     If Len(needle) > 0 Then
1594         If NameInsideComponents(LCase$(needle)) Then
    stepLabel = currentIdentity & ": ScrubNeedle Pattern"
1596             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
    stepLabel = currentIdentity & ": ScrubNeedle Replace"
1598             result = regex.Replace(result, "$1" & marker)
        Else
    stepLabel = currentIdentity & ": ScrubNeedle Pattern"
1601             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
    stepLabel = currentIdentity & ": ScrubNeedle Replace"
1603             result = regex.Replace(result, "$1" & marker)
        End If
    End If
1606     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 3) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
1617     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
1618     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
1619     result = text
1620     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PrivacyScrub Global"
1622     regex.Global = True
    stepLabel = currentIdentity & ": PrivacyScrub IgnoreCase"
1624     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1626     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1628     result = regex.Replace(result, "$1<user>$2<path>")
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1630     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1632     result = regex.Replace(result, "$1<user>")
1633     roots(0) = EnvText("USERPROFILE")
1634     roots(1) = EnvText("OneDrive")
1635     roots(2) = EnvText("OneDriveCommercial")
1636     roots(3) = EnvText("MYDOCUMENTS")
1637     For k = 0 To 3
1638         If Len(roots(k)) > 0 Then
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1640             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1642             result = regex.Replace(result, "<user>$1<path>")
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1644             regex.Pattern = RootPattern(roots(k))
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1646             result = regex.Replace(result, "<user>")
        End If
    Next k
1649     names(0) = EnvText("USERNAME")
1650     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
1652     If Len(names(1)) > Len(names(0)) Then
1653         swap = names(0)
1654         names(0) = names(1)
1655         names(1) = swap
    End If
1657     machines(0) = EnvText("COMPUTERNAME")
1658     machines(1) = EnvText("USERDOMAIN")
1659     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
1660     For k = 0 To 1
1661         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
1663     For k = 0 To 2
1664         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1667     regex.Pattern = "(^|[^\\\w:])(?:\\\\){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1669     result = regex.Replace(result, "$1<share>")
1670     PrivacyScrub = result
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
1675     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
1681     On Error Resume Next
1682     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
1684     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
1686     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
1687     If Err.Number <> 0 Then ZipReady = False
1688     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
1694     On Error Resume Next
1695     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipErrorHead FileExists"
1697     If fs.FileExists(errorFile) Then
    stepLabel = currentIdentity & ": ZipErrorHead OpenTextFile"
1699         Set stream = fs.OpenTextFile(errorFile, 1)
    stepLabel = currentIdentity & ": ZipErrorHead ReadAll"
1701         text = stream.ReadAll
    stepLabel = currentIdentity & ": ZipErrorHead Close"
1703         stream.Close
    End If
1705     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
1706     If Len(text) > 300 Then text = Left$(text, 300)
1707     If Len(text) = 0 Then text = "no error text"
1708     ZipErrorHead = PrivacyScrub(text)
1709     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
1715     On Error Resume Next
1716     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1718     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1720     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
1721     Err.Clear
End Sub

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
1728     ZipRemoveOld folder
1729     quotedFolder = Replace(folder, "'", "''")
1730     quotedZip = Replace(folder & ".zip", "'", "''")
1731     quotedError = Replace(errorFile, "'", "''")
1732     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
1736     code = CreateObject("WScript.Shell").Run(command, 0, True)
1737     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
1739     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
1747     On Error GoTo Failed
1748     zipPath = folder & ".zip"
1749     Set fs = CreateObject("Scripting.FileSystemObject")
1750     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
1752     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
1754     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
1756     stream.Close
1757     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1759     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1761     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1763     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
1765     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
1766     started = Now
1767     lastSize = -1
1768     Do While DateDiff("s", started, Now) < 120
1769         pause = Timer + 0.25
1770         Do While Timer >= pause - 0.25 And Timer < pause
1771             DoEvents
        Loop
1773         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
1775         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
1777         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
1779             Set innerSpace = zipSpace.Items.Item(0).GetFolder
1780             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
1782                 If innerSpace.Items.Count >= wanted And size > 22 Then
1783                     If size = lastSize Then steady = steady + 1 Else steady = 0
1784                     If steady >= 8 Then
1785                         complete = True
1786                         Exit Do
                    End If
                End If
            End If
        End If
1791         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
1794     ZipWithShell = complete And ZipReady(zipPath)
1795     Exit Function
Failed:
1797     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
1803     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
1805         If mitigations.Exists(CStr(itemName)) Then
1806             If Len(text) > 0 Then text = text & " "
1807             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1810     ZipMitigationLine = "mitigations: " & text
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String
1819     zipPath = folder & ".zip"
1820     errorFile = folder & "-zip-error.txt"
1821     On Error Resume Next
1822     ZipRemoveOld folder
1823     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
1824     Err.Clear
1825     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
1826     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
1828     app.CloseAllDocuments True
1829     Err.Clear
1830     If ZipPowerShell(folder, errorFile) Then
1831         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
1832         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
1833         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
1834         MakeZip = True: Exit Function
    End If
1836     Err.Clear
1837     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
1838     RecordMitigation "zip-shell-application", True, True
1839     If ZipWithShell(folder) Then
1840         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
1841         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
1842         MakeZip = True
    Else
1844         Err.Clear
1845         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
1847     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
1852     needle = """status"":" & Quote(status) & ",""error"""
1853     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
1859     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
1860     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
1865     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
1867     TryTopologySelect = topology.Select4(appendSelection, data)
1868     Exit Function
Failed:
1870     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
1875     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
1876     mitigations(itemName) = mitigations(itemName) + 1
1877     If primaryFailed Then
1878         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
1879         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
1880         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
1886     For Each itemName In mitigations.Keys
1887         If Len(entries) > 0 Then entries = entries & " "
1888         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
1889         If primaryFailures.Exists(itemName) Then
1890             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1893     If Len(entries) = 0 Then entries = "none"
1894     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
1899     For Each itemName In mitigations.Keys
1900         If Len(entries) > 0 Then entries = entries & ","
1901         counts = "{""count"":" & CStr(mitigations(itemName))
1902         If primaryFailures.Exists(itemName) Then
1903             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
1905         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
1907     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
1912     Set fs = CreateObject("Scripting.FileSystemObject")
1913     If Len(tried) > 0 Then tried = tried & "; "
1914     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
1916     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
1923     Set fs = CreateObject("Scripting.FileSystemObject")
1924     Select Case kind
        Case "part"
1926             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
1928             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
1930             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1932     If Len(override) > 0 Then
1933         candidate = TryTemplate(override, tried)
1934         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1937     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1938     If Len(defaultTemplate) > 0 Then
1939         candidate = TryTemplate(defaultTemplate, tried)
1940         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1943     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
1945     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1947     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1949     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1951     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1953     extension = fs.GetExtensionName(filename)
1954     For Each folder In Split(folders, ";")
1955         folder = Trim$(CStr(folder))
1956         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1958             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1959             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1961             match = fs.BuildPath(folder, "*." & extension)
1962             If Len(tried) > 0 Then tried = tried & "; "
1963             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
1965             If fs.FolderExists(folder) Then
1966                 match = Dir$(match)
1967                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1969                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1970                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1971                     match = Dir$()
                Loop
            End If
        End If
    Next folder
1976     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
1980     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
1986     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
1987     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
1988     ExportGuard path
1989     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    ' Right after SolidWorks writes a DXF or a PDF the builder made: a DXF is text and is scrubbed like one; a PDF is scanned for the names (not
    ' rewritten). A PDF with a name in it, or either file that cannot be read, is deleted and the row fails. The .sld* files are compressed and
    ' are not scanned (the stamp in them is documented); a STEP file has its own guard.
    Dim fs As Object, ext As String, text As String, cleaned As String, failed As Boolean
1997     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
1999     ext = LCase$(fs.GetExtensionName(path))
2000     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
2002     If Not fs.FileExists(path) Then Exit Sub
2003     On Error Resume Next
2004     If ext = "dxf" Then
2005         text = SweepRead(path)
2006         If Err.Number = 0 Then
2007             cleaned = PrivacyScrub(text)
2008             If cleaned <> text Then SweepWrite path, cleaned
        End If
2010         failed = (Err.Number <> 0)
    Else
2012         failed = StrayHasNeedle(path)
2013         If Err.Number <> 0 Then failed = True
    End If
2015     Err.Clear
2016     On Error GoTo 0
2017     If failed Then
2018         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
2019         Err.Raise 5, , "privacy: " & ext & " carried a personal name"
    End If
End Sub

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
2026     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
2028     value = CStr(doc.SummaryInfo(field))
2029     If Err.Number <> 0 Then
2030         Err.Clear
2031         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
2033         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
2035         result = NEUTRAL_VALUE
    Else
2037         result = "set by SolidWorks (redacted)"
    End If
2039     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
2044     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
2050     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
2055     For field = 2 To 5
2056         status = SummaryStatus(field)
2057         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
2063     labels = Array("author", "keywords", "comment", "savedby")
2064     For field = 2 To 5
2065         status = rbStatus(field)
2066         If Len(status) = 0 Then status = "not read"
2067         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
2069     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
2075     If launched Then
2076         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
2078         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
2080         note = "user name notice: shown, answer OK"
    End If
2082     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
2087     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepText Type"
2089     stream.Type = 2
    stepLabel = currentIdentity & ": SweepText Charset"
2091     stream.Charset = charset
    stepLabel = currentIdentity & ": SweepText Open"
2093     stream.Open
    stepLabel = currentIdentity & ": SweepText LoadFromFile"
2095     stream.LoadFromFile path
    stepLabel = currentIdentity & ": SweepText ReadText"
2097     text = stream.ReadText
    stepLabel = currentIdentity & ": SweepText Close"
2099     stream.Close
2100     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
2106     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepReencodes Type"
2108     stream.Type = 2
    stepLabel = currentIdentity & ": SweepReencodes Charset"
2110     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": SweepReencodes Open"
2112     stream.Open
    stepLabel = currentIdentity & ": SweepReencodes WriteText"
2114     stream.WriteText text
    stepLabel = currentIdentity & ": SweepReencodes Position"
2116     stream.Position = 0
    stepLabel = currentIdentity & ": SweepReencodes Type"
2118     stream.Type = 1
    stepLabel = currentIdentity & ": SweepReencodes Position"
2120     stream.Position = 3
    stepLabel = currentIdentity & ": SweepReencodes Read"
2122     again = stream.Read
    stepLabel = currentIdentity & ": SweepReencodes Close"
2124     stream.Close
2125     same = (UBound(again) = UBound(bytes))
2126     If same Then
2127         For i = 0 To UBound(bytes)
2128             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
2131     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
2139     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepRead Type"
2141     stream.Type = 1
    stepLabel = currentIdentity & ": SweepRead Open"
2143     stream.Open
    stepLabel = currentIdentity & ": SweepRead LoadFromFile"
2145     stream.LoadFromFile path
    stepLabel = currentIdentity & ": SweepRead Size"
2147     size = stream.Size
2148     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
2149     If size = 0 Then
    stepLabel = currentIdentity & ": SweepRead Close"
2151         stream.Close
2152         sweepEncoding = "utf-8"
2153         SweepRead = ""
2154         Exit Function
    End If
    stepLabel = currentIdentity & ": SweepRead Read"
2157     bytes = stream.Read
    stepLabel = currentIdentity & ": SweepRead Close"
2159     stream.Close
2160     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
2161         sweepEncoding = "utf-16-le-bom"
2162         SweepRead = SweepText(path, "unicode")
2163         Exit Function
    End If
2165     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
2166         sweepEncoding = "utf-16-be-bom"
2167         SweepRead = SweepText(path, "unicodeFFFE")
2168         Exit Function
    End If
2170     If size >= 3 Then
2171         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
2172             sweepEncoding = "utf-8-bom"
2173             SweepRead = SweepText(path, "utf-8")
2174             Exit Function
        End If
    End If
2177     For i = 0 To UBound(bytes)
2178         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
2180     text = SweepText(path, "utf-8")
2181     If SweepReencodes(text, bytes) Then
2182         sweepEncoding = "utf-8"
2183         SweepRead = text
2184         Exit Function
    End If
2186     sweepEncoding = "ansi"
2187     channel = FreeFile
2188     Open path For Binary Access Read As #channel
2189     text = Space$(LOF(channel))
2190     Get #channel, , text
2191     Close #channel
2192     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
2198     Select Case sweepEncoding
        Case "utf-8"
2200             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
2202             Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepWrite Type"
2204             stream.Type = 2
2205             If sweepEncoding = "utf-16-le-bom" Then
    stepLabel = currentIdentity & ": SweepWrite Charset"
2207                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
    stepLabel = currentIdentity & ": SweepWrite Charset"
2210                 stream.Charset = "unicodeFFFE"
            Else
    stepLabel = currentIdentity & ": SweepWrite Charset"
2213                 stream.Charset = "utf-8"
            End If
    stepLabel = currentIdentity & ": SweepWrite Open"
2216             stream.Open
    stepLabel = currentIdentity & ": SweepWrite WriteText"
2218             stream.WriteText text
    stepLabel = currentIdentity & ": SweepWrite SaveToFile"
2220             stream.SaveToFile path, 2
    stepLabel = currentIdentity & ": SweepWrite Close"
2222             stream.Close
        Case Else
2224             Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": SweepWrite FileExists"
2226             If fs.FileExists(path) Then fs.DeleteFile path, True
2227             channel = FreeFile
2228             Open path For Binary Access Write As #channel
2229             Put #channel, , text
2230             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
2237     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": ReadLatin1 Type"
2239     stream.Type = 2
    stepLabel = currentIdentity & ": ReadLatin1 Charset"
2241     stream.Charset = "iso-8859-1"
    stepLabel = currentIdentity & ": ReadLatin1 Open"
2243     stream.Open
    stepLabel = currentIdentity & ": ReadLatin1 LoadFromFile"
2245     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadLatin1 Size"
2247     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
    stepLabel = currentIdentity & ": ReadLatin1 ReadText"
2249     text = stream.ReadText
    stepLabel = currentIdentity & ": ReadLatin1 Close"
2251     stream.Close
2252     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
2258     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": BytesAsLatin1 Type"
2260     stream.Type = 2
    stepLabel = currentIdentity & ": BytesAsLatin1 Charset"
2262     stream.Charset = charset
    stepLabel = currentIdentity & ": BytesAsLatin1 Open"
2264     stream.Open
    stepLabel = currentIdentity & ": BytesAsLatin1 WriteText"
2266     stream.WriteText text
    stepLabel = currentIdentity & ": BytesAsLatin1 Position"
2268     stream.Position = 0
    stepLabel = currentIdentity & ": BytesAsLatin1 Type"
2270     stream.Type = 1
2271     If charset = "utf-8" Then skip = 3
2272     If charset = "unicode" Then skip = 2
    stepLabel = currentIdentity & ": BytesAsLatin1 Position"
2274     stream.Position = skip
    stepLabel = currentIdentity & ": BytesAsLatin1 Size"
2276     If stream.Size > skip Then
    stepLabel = currentIdentity & ": BytesAsLatin1 Read"
2278         bytes = stream.Read
2279         For i = 0 To UBound(bytes)
2280             result = result & ChrW(bytes(i))
        Next i
    End If
    stepLabel = currentIdentity & ": BytesAsLatin1 Close"
2284     stream.Close
2285     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
2291     ok = True
2292     For i = 1 To Len(text)
2293         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
2295     If ok Then
2296         For i = 1 To Len(text)
2297             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
2300     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
2306     For code = 65 To 90
2307         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
2309     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
2317     unit = 1
2318     If wide Then unit = 2
2319     If Len(needle) > 0 Then
2320         pos = InStr(1, data, needle, vbBinaryCompare)
2321         Do While pos > 0 And Not found
2322             before = ""
2323             after = ""
2324             If pos > unit Then before = Mid$(data, pos - unit, 1)
2325             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
2326             If word Then
2327                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
2329                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
2331             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
2334     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
2342     data = AsciiLower(ReadLatin1(path, 4194304))
2343     words(0) = EnvText("USERNAME")
2344     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
2345     words(2) = EnvText("COMPUTERNAME")
2346     words(3) = EnvText("USERDOMAIN")
2347     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
2348     For k = 0 To 4
2349         word = words(k)
2350         If Len(word) > 0 Then
2351             isWord = NameInsideComponents(LCase$(word))
2352             forms(0) = word
2353             forms(1) = LCase$(word)
2354             forms(2) = UCase$(word)
2355             For f = 0 To 2
2356                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
2357                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
2358                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
2359                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                End If
            Next f
        End If
    Next k
2364     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
2369     For attempt = 1 To 3
2370         If Not done Then
2371             On Error Resume Next
2372             Err.Clear
    stepLabel = currentIdentity & ": SweepDelete FileExists"
2374             If fs.FileExists(path) Then fs.DeleteFile path, True
    stepLabel = currentIdentity & ": SweepDelete FileExists"
2376             done = (Err.Number = 0 And Not fs.FileExists(path))
2377             Err.Clear
2378             On Error GoTo 0
        End If
    Next attempt
2381     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
2386     For attempt = 1 To 3
2387         If Not done Then
2388             On Error Resume Next
2389             Err.Clear
    stepLabel = currentIdentity & ": SweepTruncate CreateTextFile" & " " & apiInputs & " " & callInputs
2391             fs.CreateTextFile(path, True).Close
2392             done = (Err.Number = 0)
2393             Err.Clear
2394             On Error GoTo 0
        End If
    Next attempt
2397     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
2401     If Len(notes) > 0 Then notes = notes & " | "
2402     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
2411     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
2412     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
2413     why = "stray file, name found"
2414     On Error Resume Next
2415     hit = StrayHasNeedle(path)
2416     If Err.Number <> 0 Then
2417         hit = True
2418         why = "stray file, unreadable"
    End If
2420     Err.Clear
2421     On Error GoTo 0
2422     If Not hit Then Exit Sub
2423     If SweepDelete(fs, path) Then
2424         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
2426         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
2428         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean
    stepLabel = currentIdentity & ": SweepFile GetFileName"
2437     fileName = fs.GetFileName(path)
    stepLabel = currentIdentity & ": SweepFile GetExtensionName"
2439     ext = LCase$(fs.GetExtensionName(path))
2440     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
2441         If Not SweepDelete(fs, path) Then
2442             If SweepTruncate(fs, path) Then
2443                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
2445                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
2448         Exit Sub
    End If
2450     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
2451         SweepStray fs, path, fileName, ext, notes
2452         Exit Sub
    End If
2454     For attempt = 1 To 3
2455         If Not done Then
2456             On Error Resume Next
2457             Err.Clear
2458             text = SweepRead(path)
2459             If Err.Number = 0 Then
2460                 cleaned = PrivacyScrub(text)
2461                 If cleaned <> text Then SweepWrite path, cleaned
            End If
2463             done = (Err.Number = 0)
2464             Err.Clear
2465             On Error GoTo 0
        End If
    Next attempt
2468     If done Then Exit Sub
2469     sweepEmptiedCount = sweepEmptiedCount + 1
2470     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
2471     sweepEmptied = sweepEmptied & fileName
2472     If SweepTruncate(fs, path) Then
2473         SweepNote notes, "privacy sweep: " & fileName & " truncated (unreadable)"
    ElseIf SweepDelete(fs, path) Then
2475         SweepNote notes, "privacy sweep: " & fileName & " removed (unreadable)"
    Else
2477         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long
2483     On Error Resume Next
    stepLabel = currentIdentity & ": SweepFolder GetFolder"
2485     For Each item In fs.GetFolder(dirPath).Files
    stepLabel = currentIdentity & ": SweepFolder Path"
2487         list = list & item.Path & vbLf
    Next item
2489     entries = Split(list, vbLf)
2490     For i = 0 To UBound(entries)
2491         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
2493     list = ""
    stepLabel = currentIdentity & ": SweepFolder GetFolder"
2495     For Each item In fs.GetFolder(dirPath).SubFolders
    stepLabel = currentIdentity & ": SweepFolder Path"
2497         list = list & item.Path & vbLf
    Next item
2499     entries = Split(list, vbLf)
2500     For i = 0 To UBound(entries)
2501         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
2508     Set fs = CreateObject("Scripting.FileSystemObject")
2509     SweepFolder fs, folder, notes
2510     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2518     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2520     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2522     doc.SummaryInfo(4) = ""
2523     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2525     doc.SummaryInfo(5) = NEUTRAL_VALUE
2526     Err.Clear
2527     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
2529     Set manager = doc.Extension.CustomPropertyManager("")
2530     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
2532         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
2534         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
2537     configs = doc.GetConfigurationNames()
2538     If Not IsEmpty(configs) Then
2539         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
2541             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
2542             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
2544                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
2546                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
2554     text = Replace(text, "\", "\\")
2555     text = Replace(text, Chr$(34), "\" & Chr$(34))
2556     text = Replace(text, vbCr, "\r")
2557     text = Replace(text, vbLf, "\n")
2558     text = Replace(text, vbTab, "\t")
2559     For code = 0 To 31
2560         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
2562     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
2567     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
2568     Set regex = CreateObject("VBScript.RegExp")
2569     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
2573     text = PrivacyScrub(text)
2574     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
2575     text = regex.Replace(text, "<path>")
2576     regex.Pattern = "\\\\[^\s""']+"
2577     text = regex.Replace(text, "<path>")
2578     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
2579     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
2584     Set stream = CreateObject("ADODB.Stream")
2585     stream.Type = 2
2586     stream.Charset = "utf-8"
2587     stream.Open
2588     stream.WriteText text
2589     stream.Position = 0
2590     stream.Type = 1
2591     stream.Position = 3
2592     Set binaryStream = CreateObject("ADODB.Stream")
2593     binaryStream.Type = 1
2594     binaryStream.Open
2595     stream.CopyTo binaryStream
2596     binaryStream.SaveToFile path, 2
2597     binaryStream.Close
2598     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
2604     If Not replayingPicks Then RememberPick entity, appendSelection, mark
2605     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
2607     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
2609     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
2612     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
2614     If TypeOf entity Is SldWorks.SketchSegment Then
2615         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
2617         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
2619         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
2623         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
2624         selected = TryTopologySelect(topology, appendSelection, data)
2625         afterSelect = before
2626         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
2628             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
2629             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
2630             If Select4Grew(appendSelection, before, afterSelect) Then
2631                 RecordMitigation "select4-false-but-selected", True
2632                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
2633                 selected = True
            End If
        End If
2636         If Not selected Then
2637             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
2639             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
2640                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
2642             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
2649     If Not appendSelection Then pickCount = 0
2650     If pickCount < 0 Then Exit Sub
2651     If pickCount > 3 Then
2652         pickCount = -1
2653         Exit Sub
    End If
2655     Set pickEntities(pickCount) = entity
2656     pickAppends(pickCount) = appendSelection
2657     pickMarks(pickCount) = mark
2658     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
2664     If appendSelection Then
2665         Select4Grew = (after = before + 1)
    Else
2667         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
2676     If Not appendSelection Then Exit Function
2677     RecordMitigation "multiselect2-append-count", True
2678     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
2679     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
2680     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
2681     If after <> before + 1 Then Exit Function
2682     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
2683     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2689     If Not IsArray(matrix) Then Exit Function
2690     first = LBound(matrix)
2691     If UBound(matrix) - first < 12 Then Exit Function
2692     For i = 0 To 12
2693         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2695     For i = 0 To 2
2696         For j = 0 To 2
2697             dot = 0#
2698             For k = 0 To 2
2699                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2701             expected = 0#
2702             If i = j Then expected = 1#
2703             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2706     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2712     first = LBound(matrix)
2713     scaleFactor = CDbl(matrix(first + 12))
2714     For j = 0 To 2
2715         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2717     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2722     For i = LBound(values) To UBound(values)
2723         If i > LBound(values) Then text = text & ","
2724         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2726     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2730     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
2740     matrix = view.ModelToViewTransform.ArrayData
2741     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2742     first = LBound(matrix)
2743     For i = 0 To 5
2744         ones = 0
2745         zeros = 0
2746         For j = 0 To 2
2747             If i < 3 Then
2748                 value = CDbl(matrix(first + 3 * i + j))
            Else
2750                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2752             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2753             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2755         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2757     For i = 0 To 2
2758         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2765     first = LBound(matrix)
2766     For j = 0 To 2
2767         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2769     For i = 0 To 2
2770         For j = 0 To 2
2771             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2774     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
2780     first = LBound(matrix)
2781     For i = 0 To 2
2782         For j = 0 To 2
2783             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2786     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2790     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2798     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2803     For i = 0 To 2
2804         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2806     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model metres: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2812     stored = record(key)
2813     If convert = 0 Then
2814         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2816         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model metres. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
2827     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
2829     matrix = view.ModelToViewTransform.ArrayData
2830     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
2832     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2833     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2834     Set found = New Collection
2835     For Each entity In raw
    stepLabel = currentIdentity & ": DrawingEdges GetCurve"
2837         Set curve = entity.GetCurve()
2838         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": DrawingEdges IsLine"
2840             If curve.IsLine() Then
2841                 Set record = CreateObject("Scripting.Dictionary")
2842                 record("kind") = "line"
2843                 Set record("entity") = entity
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
2845                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
2847                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges Add"
2849                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": DrawingEdges CircleParams"
2852                 parameters = curve.CircleParams
2853                 Set record = CreateObject("Scripting.Dictionary")
2854                 record("kind") = "circle"
2855                 Set record("entity") = entity
2856                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: centre x, y, z, axis x, y, z, radius.
2858                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
2859                 record("radius") = CDbl(parameters(6))
2860                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": DrawingEdges Add"
2862                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": DrawingEdges Count"
2867     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2868     chosen = -1
2869     For convert = 0 To 1
2870         ok = True
2871         For Each record In found
2872             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2873             If record("kind") = "line" Then
2874                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2877         If ok Then
2878             chosen = convert
2879             Exit For
        End If
    Next convert
2882     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2883     spaceName = IIf(chosen = 0, "model", "view")
2884     For Each record In found
2885         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2886         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
2887         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its centre, 2 x radius long.
2890             axis = record("axis")
2891             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
2893             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
2894             If Abs(size - 1#) > 0.000001 Then
2895                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
2897                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
2899                 record("faceOn") = 0
            Else
2901                 record("faceOn") = -1
            End If
2903             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
2906     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2912     For Each record In records
2913         If record("kind") = "line" Then
2914             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2915                 Set PlanSingle = record
2916                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
2925     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
2927     For Each key In record.Keys
2928         If IsObject(record(key)) Then
2929             Set copy(key) = record(key)
        Else
2931             copy(key) = record(key)
        End If
    Next key
2934     copy("rung") = rung
2935     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
2941     For Each record In records
2942         If record("kind") = "circle" Then
2943             If record("faceOn") = 1 Then
2944                 centre = record("a")
2945                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
2947                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
2948                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
2958     For Each record In records
2959         If record("kind") = "line" Then
2960             a = record("a")
2961             b = record("b")
2962             runX = b(0) - a(0)
2963             runY = b(1) - a(1)
2964             size = Sqr(runX * runX + runY * runY)
2965             If size > 0.000000001 Then
2966                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
2967                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
2968                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
2969                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
2970                         Set PlanLine = record
2971                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centred on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
2982     For Each record In records
2983         If record("kind") = "circle" Then
2984             If NearFlat(record("a"), point) Then
2985                 Set PlanReference = record
2986                 Exit Function
            End If
        End If
    Next record
2990     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its centre, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
2997     For Each record In records
2998         If record("kind") = "circle" Then
2999             If record("faceOn") = 0 Then
3000                 centre = record("a")
3001                 axisFlat = record("flatAxis")
3002                 runX = point(0) - centre(0)
3003                 runY = point(1) - centre(1)
3004                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
3006                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
3007                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
3018     dx = second(0) - first(0)
3019     dy = second(1) - first(1)
3020     length = Sqr(dx * dx + dy * dy)
3021     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3022     Set lineRecord = PlanSingle(records, first, second)
3023     If Not lineRecord Is Nothing Then
3024         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3026         DimensionPlan.Add lineRecord
3027         Exit Function
    End If
3029     Set one = PlanReference(records, first, dx / length, dy / length)
3030     Set two = PlanReference(records, second, dx / length, dy / length)
3031     If Not one Is Nothing And Not two Is Nothing Then
3032         If Not one Is two Then
3033             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3035             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
3037             DimensionPlan.Add two
3038             Exit Function
        End If
    End If
3041     Set lineRecord = PlanDiameter(records, first, second, length)
3042     If Not lineRecord Is Nothing Then
3043         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3045         DimensionPlan.Add lineRecord
3046         Exit Function
    End If
3048     Set one = PlanRim(records, first, dx / length, dy / length)
3049     Set two = PlanRim(records, second, dx / length, dy / length)
3050     If one Is Nothing And two Is Nothing Then Exit Function
3051     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
3052     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
3053     If one Is Nothing Or two Is Nothing Then Exit Function
3054     If one("entity") Is two("entity") Then Exit Function
3055     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3057     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
3059     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3063     On Error GoTo Failed
3064     Pick entity, appendSelection, 0
3065     TryPick = True
3066     Exit Function
Failed:
3068     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3074     For Each record In plan
3075         If Len(kinds) > 0 Then kinds = kinds & "+"
3076         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
3079     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
3081     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
3083     doc.ClearSelection2 True
3084     Set pickView = view
3085     i = 0
3086     For Each record In plan
3087         If Not TryPick(record("entity"), i > 0) Then
3088             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
3090             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3091             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3093         i = i + 1
    Next record
3095     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
3097     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
3099     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
3101     Set display = doc.AddDimension2(textX, textY, 0#)
3102     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
3104     Set dimensionValue = display.GetDimension2(0)
3105     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
3107     measured = dimensionValue.SystemValue / 0.001
3108     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
3110     doc.ClearSelection2 True
3111     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3117     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
3119     Set view = drawingInterface.GetFirstView()
3120     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
3122         Set display = view.GetFirstDisplayDimension5()
3123         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
3125             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3126             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
3128             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
3130             If seen.Exists(key) Then
3131                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
3134                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
3137             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
3140         Set view = view.GetNextView()
    Loop
3142     For i = LBound(expected) To UBound(expected)
3143         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
3145         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3146         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
3148             seen.Remove key
        Else
3150             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
3154     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3155     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
3162     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
3164     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3165     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
3167     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3168     If Err.Number = 0 Then SaveFile path
3169     failureNumber = Err.Number
3170     failure = Err.Description
3171     failingStep = stepLabel
3172     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
3174     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3175     stepLabel = failingStep
3176     On Error GoTo 0
3177     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3178     stepLabel = currentIdentity & ": DXF file check"
3179     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
3181     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
3183     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
3185     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
