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
Private sweepListFailed As Boolean
Private sweepAnsiSkipped As Boolean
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
107     On Error GoTo Fatal
108     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
111     target = PackageOutputRoot()
112     finalMessage = PersonalPathReason(target)
113     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
115     Set app = Application.SldWorks
116     Set fs = CreateObject("Scripting.FileSystemObject")
117     runFolder = PackageNewestRun(target)
118     If Not IsUnattended() Then
119         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
121     runFolder = Trim$(runFolder)
122     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
123         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
125     If Len(runFolder) = 0 Then
126         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
127         Exit Sub
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run made in a personal folder would put that path into every drawing.
130     finalMessage = PackageRunFolderReason(runFolder)
131     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
133     If Not fs.FolderExists(runFolder) Then
134         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
135         GoTo Cleanup
    End If
137     finalMessage = PackageTemplateRefusal()
138     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
140     noticeNote = NoticeStep(False)
141     If Len(noticeNote) = 0 Then
142         finalMessage = "Canceled at the user name notice. Nothing was drawn."
143         GoTo Cleanup
    End If
145     For i = 2 To 5
146         rbStatus(i) = ""
    Next i
148     sweepEmptied = ""
149     sweepEmptiedCount = 0
150     sweepListFailed = False
151     sweepAnsiSkipped = False
152     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
154     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
155     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
157     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
159     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
160     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
162     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
164     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
165     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
167     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
169     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
170     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
172     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
174     revision = app.RevisionNumber()
175     pieces = Split(revision, ".")
176     swMajor = CLng(pieces(0))
177     version = CStr(CLng(pieces(0)) + 1992)
178     build = "0"
179     If UBound(pieces) > 0 Then
180         build = pieces(1)
181         For i = 2 To UBound(pieces)
182             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
186     EnsureFolder fs, target
187     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
189     folder = fs.BuildPath(target, outName)
190     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
192     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
193         attempt = attempt + 1
194         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
196         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
199     fs.CreateFolder folder
200     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
202     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
204     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & fs.GetFileName(runFolder) & "; output folder " & outName & "; personal-path check: passed (output folder and run folder)"
205     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
206     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
207     For i = 0 To PackageCount() - 1
208         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
210     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
212     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
213     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
215     swept = True
216     sweepNotes = PrivacySweep(folder)
217     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
218     zipMade = False
219     If Not sweepListFailed Then zipMade = MakeZip(folder)        ' a folder that could not be checked is never zipped
220     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
222     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
223     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
224     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
226     AppendLog folder, "setup", "finish", 0, 0, finishText
227     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
230     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
231     On Error Resume Next
232     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
233     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
234     Resume Cleanup
Cleanup:
236     On Error Resume Next
237     Err.Clear
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
239     If Len(folder) > 0 And Not swept Then
240         swept = True
241         sweepNotes = PrivacySweep(folder)
242         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
244     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
246     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
247     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
248     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
250     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
251     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
252     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
254     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
255     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
256     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
258     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
259     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
260     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
262     If Len(finalMessage) > 0 Then
263         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
265         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
267             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
270             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
272         Err.Clear
273         MsgBox PrivacyScrub(finishText), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
281     rootFolder = OUTPUT_FOLDER
282     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
283     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
284     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" when the run folder is neutral, else the refusal. A part keeps its own save path inside the file and a drawing references the part's path,
    ' so drawings made from a run in a personal folder would carry that path. The text never repeats the folder.
290     If Not DriveRooted(runFolder) Then
291         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    ElseIf Len(PersonalWhy(runFolder, True)) > 0 Then
293         PackageRunFolderReason = "This run was made in a personal folder, so its parts carry that folder's path. Run the Fixture Builder " & BUILDER_VERSION & " or later first; it saves to " & DefaultOutputRoot() & "."
    End If
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
300     On Error Resume Next
301     path = ResolveTemplate("drawing")
302     Err.Clear
303     On Error GoTo 0
304     If Len(path) > 0 Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
310     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
312     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
314     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
316         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
317             If best Is Nothing Then
318                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
320                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
325     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String
330     noun = "drawings"
331     If total = 1 Then noun = "drawing"
332     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
334     If sweepListFailed Then
335         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent."
    ElseIf zipMade Then
337         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
339         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
346     channel = FreeFile
347     Open folder & "\FixtureDrawings.log" For Append As #channel
348     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
351     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
360     On Error GoTo Failed
361     Set doc = Nothing
362     Set loadedDocs = Nothing
363     attemptErrorsSaved = False
364     started = Timer
365     identity = PackageId(index)
366     currentIdentity = identity
367     currentFolder = folder
368     Set mitigations = CreateObject("Scripting.Dictionary")
369     Set primaryFailures = CreateObject("Scripting.Dictionary")
370     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
371     apiInputs = "": callInputs = ""
372     stepLabel = identity & ": preflight"
373     status = "failed"
374     files = "[]"
375     Set fs = CreateObject("Scripting.FileSystemObject")
376     Select Case PackageState(index)
        Case 1
378             status = "not_scripted"
379             message = PackageReason(index)
        Case Else
381             If major < 26 Then
382                 status = "not_scripted"
383                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & ".sldprt") Then
385                 status = "skipped"
386                 message = "the part file is not in this folder"
            Else
388                 AttemptPackage index, folder
389                 status = "ok"
390                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
            End If
    End Select
393     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
396     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
397     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
398     status = "failed"
399     files = "[]"
400     Resume Finished
Finished:
402     On Error GoTo CleanupFailed
403     If status <> "ok" Then PackageRemoveFiles folder, identity
404     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
406         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
408         app.CloseDoc doc.GetTitle()
    End If
410     Set doc = Nothing
411     If Not loadedDocs Is Nothing Then
412         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
414             app.CloseDoc CStr(title)
        Next title
    End If
417     Set loadedDocs = Nothing
418     On Error GoTo ReportFailed
419     elapsed = Timer - started
420     If elapsed < 0 Then elapsed = elapsed + 86400#
421     PackageRow identity, status, message, files, version, build, elapsed
422     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
423     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
426     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
427     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
428     status = "failed"
429     files = "[]"
430     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
433     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
438     priorRows = resultRows
439     If Len(priorRows) > 0 Then priorRows = priorRows & ","
440     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
444     resultRows = priorRows & resultRow
445     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Sub PackageRemoveFiles(ByVal folder As String, ByVal identity As String)
    ' A drawing that did not finish leaves no half-made file behind.
    Dim fs As Object, extension As Variant, path As String
451     Set fs = CreateObject("Scripting.FileSystemObject")
452     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
454         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
456         If fs.FileExists(path) Then fs.DeleteFile path
    Next extension
End Sub

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
465     identity = currentIdentity
466     Set loadedDocs = New Collection
467     Set fs = CreateObject("Scripting.FileSystemObject")
468     template = ResolveTemplate("drawing")
469     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
471     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & ".sldprt", swDocPART, swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
472     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
473     Require model, "The drawing model could not be opened"
    stepLabel = currentIdentity & ": AttemptPackage Add"
475     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
477     Set doc = app.NewDocument(template, 0, 0#, 0#)
478     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
480     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
482     attemptOldErrors = doc.ShowFeatureErrorDialog
483     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
485     doc.ShowFeatureErrorDialog = False
486     BuildPackage index
487     PackageFinish
488     BlankProperties
489     BuildPackageTitle index
490     native = identity & ".slddrw"
491     pdfFile = identity & ".pdf"
492     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
494     SaveFile fs.BuildPath(folder, native)
495     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
497     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
499     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
500     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
502     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
507     stepLabel = currentIdentity & ": " & kind & " file check"
508     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
510     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
512     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
514     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partId As String, ByVal lowMm As Variant, ByVal highMm As Variant)
518     packagePart = packageFolder & "\" & partId & ".sldprt"
519     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
520     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
521     Set packageViews = CreateObject("Scripting.Dictionary")
522     Set packageRecords = CreateObject("Scripting.Dictionary")
523     Set packageDrops = CreateObject("Scripting.Dictionary")
524     Set packageSpaces = CreateObject("Scripting.Dictionary")
525     Set packageTitle = CreateObject("Scripting.Dictionary")
526     packageOrder = ""
527     packageDimCount = 0
528     packageRatioN = 1#
529     packageRatioD = 1#
530     packageSheetW = 0.297
531     packageSheetH = 0.21
532     packageScalePending = False
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
539     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
541     values = sheetObject.GetProperties2()
542     If Err.Number <> 0 Then
543         Err.Clear
544         Exit Function
    End If
546     On Error GoTo 0
547     If Not IsArray(values) Then Exit Function
548     first = LBound(values)
549     If UBound(values) - first < 6 Then Exit Function
550     same = False
551     If UBound(values) - first >= 7 Then same = values(first + 7)
552     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
558     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
560     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
561     If found = wanted Then Exit Sub
562     mitigation = "drawing-" & what & "-set"
563     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
565     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
567     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
568     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
569     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
570     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
575     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
577     Set sheetObject = drawingInterface.GetCurrentSheet()
578     Require sheetObject, "The new drawing has no current sheet"
579     Set packageSheetObject = sheetObject
580     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
581     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
582     properties = PackageSheetProperties(sheetObject)
583     If paper >= 0 Then
584         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
585         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
586         If CLng(properties(0)) <> paper Then
587             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
590             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
591             properties = PackageSheetProperties(sheetObject)
592             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
593             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
594             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
597     If Not IsEmpty(properties) Then
598         packageSheetW = CDbl(properties(5))
599         packageSheetH = CDbl(properties(6))
    End If
601     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
603     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
604     packageRatioN = numerator
605     packageRatioD = denominator
606     properties = PackageSheetProperties(sheetObject)
607     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
609         RecordMitigation "drawing-sheet-scale-from-views", True, True
610         packageScalePending = True
611         text = "unknown"
    Else
613         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
614         text = CStr(CBool(properties(4)))
    End If
616     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
622     wanted = packageRatioN / packageRatioD
623     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
625     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
627         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
629         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
631         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
633         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
634         If ownD = 0 Then
635             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
637             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
640     If packageScalePending Then
641         packageScalePending = False
642         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
649     doc.ClearSelection2 True
650     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
652     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
653     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
655     doc.ClearSelection2 True
656     PackageCheckScale created, what, ownN, ownD
657     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
662     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
664     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
666     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
668     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
670     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
671     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
673     doc.ClearSelection2 True
674     PackageCheckScale created, what, 0#, 0#
675     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
680     On Error Resume Next
681     PackageViewAxis = ViewDrop(view)
682     If Err.Number <> 0 Then
683         PackageViewAxis = -1
684         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
689     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
694     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
696     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
698     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
700     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
702     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
709     matrix = view.ModelToViewTransform.ArrayData
710     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
714     If PackageViewAxis(view) <> axisIndex Then Exit Function
715     If signValue <> 0 Then
716         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
718     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
723     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
724     found = PackageViewAxis(created)
725     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
728     matrix = created.ModelToViewTransform.ArrayData
729     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
730     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
731     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
732     Set packageViews("base") = created
733     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
735     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
740     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
741     found = PackageViewAxis(created)
742     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
744         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
746         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
747         PackageDeleteView created
748         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
749         found = PackageViewAxis(created)
750         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
751         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
753     Set packageViews(direction) = created
754     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
756     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
761     If numerator * packageRatioD <> denominator * packageRatioN Then
762         ownN = numerator
763         ownD = denominator
    End If
765     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
767     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
768     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
769     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
771     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
777     On Error Resume Next
778     Set PackageTryPlan = DimensionPlan(records, first, second)
779     failureNumber = Err.Number
780     failure = Err.Description
781     Err.Clear
782     On Error GoTo 0
783     If failureNumber <> 0 Then
784         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
785         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
793     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
795         If plan(k).Exists("rung") Then
796             PackageRung = plan(k)("rung")
797             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
805     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
807     Set display = view.GetFirstDisplayDimension5()
808     Do While Not display Is Nothing
809         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
811         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
814     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
815     failure = Err.Number
816     Err.Clear
817     On Error GoTo 0
818     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
824     index = packageDimCount
825     packageDimCount = packageDimCount + 1
826     If index = 0 Then
827         ReDim packageValues(0)
    Else
829         ReDim Preserve packageValues(index)
    End If
831     packageValues(index) = valueMm
832     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
833     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
834     labels = Split(packageOrder, ",")
835     For k = 0 To UBound(labels)
836         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
838         If Not packageRecords.Exists(key) Then
839             Set activeView = packageViews(key)
840             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName)
841             packageDrops(key) = drop
842             packageSpaces(key) = spaceName
        End If
844         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
845         If Not plan Is Nothing Then
846             chosen = key
847             Exit For
        End If
    Next k
850     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
851     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
853     outline = activeView.GetOutline()
854     rung = PackageRung(plan)
855     If Len(rung) > 0 Then RecordMitigation rung, True, True
856     On Error Resume Next
857     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
858     failureNumber = Err.Number
859     failure = Err.Description
860     Err.Clear
861     On Error GoTo 0
862     If failureNumber <> 0 Then
863         found = InStr(1, failure, "measured ", vbTextCompare)
864         stopAt = 0
865         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
867         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
868             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
870         Err.Raise failureNumber, , failure
    End If
872     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
873     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
877         For k = 1 To plan.Count
878             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
881         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
882         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
885     For k = 0 To plan.Count - 1
886         If k > 0 Then text = text & " + "
887         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
890     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
897     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
898     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
899     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
900     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
901     For a = 0 To 1
902         For b = 0 To 1
903             For c = 0 To 1
904                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
905                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
909     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
915     first = LBound(matrix)
916     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
917     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
918     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
End Function

Private Sub PackageSection(ByVal letter As String, ByVal cutAxis As Long, ByVal lineAxis As Long, ByVal vertical As Boolean, ByVal coordinate As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    ' A section view from a line drawn in the base view, in sheet coordinates: the model points of the line go through the base view's
    ' ModelToViewTransform (model meters to sheet meters, scale and position included) and the line is extended past the view's outline.
    Dim source As Object, created As Object, segment As Object, sectionData As Object, matrix As Variant, outline As Variant
    Dim middle(2) As Double, endPoint(1) As Variant, point(2) As Double
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
    Dim firstX As Double, firstY As Double, secondX As Double, secondY As Double, placeX As Double, placeY As Double
    Dim i As Long, found As Long, side As Long, labelText As String, fitted As Variant, readText As String
    Dim sketchLine As Object, lineStart As Object, lineEnd As Object
930     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
932     matrix = source.ModelToViewTransform.ArrayData
933     For i = 0 To 2
934         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
937     outline = source.GetOutline()
938     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
939     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
940     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
941     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
942     If PackageBoxFits(matrix, outline) Then
943         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
947         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
949         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
950         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
951         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
952         matrix = fitted
953         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
955     For side = 0 To 1
956         For i = 0 To 2
957             point(i) = middle(i)
        Next i
959         point(cutAxis) = coordinate * 0.001
960         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
961         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
963     If vertical Then
964         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
965         firstX = endPoint(0)(0)
966         secondX = endPoint(0)(0)
967         firstY = bottomEdge - SECTION_MARGIN
968         secondY = topEdge + SECTION_MARGIN
    Else
970         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
971         firstX = leftEdge - SECTION_MARGIN
972         secondX = rightEdge + SECTION_MARGIN
973         firstY = endPoint(0)(1)
974         secondY = endPoint(0)(1)
    End If
976     placeX = fractionX * packageSheetW
977     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
979     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
981     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
983     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
985     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
986     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
988     readText = ""
989     On Error Resume Next
990     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
992     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
994     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
996     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
997     If Err.Number <> 0 Then
998         readText = ""
999         Err.Clear
    End If
1001     On Error GoTo 0
1002     If Len(readText) = 0 Then
1003         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1005         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1008     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1010         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1012         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
1014         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1016         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1017         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
1020     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1021     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1023     doc.ClearSelection2 True
1024     PackageCheckScale created, "section", 0#, 0#
1025     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
1027     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
1029     Set sectionData = created.GetSection()
1030     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
1032     labelText = CStr(sectionData.GetLabel())
1033     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1034     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
1036     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1042     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1043     If Len(listing) = 0 Then listing = "no dimensions"
1044     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1050     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
1052     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
1054     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
1056     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1057         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1059     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1065     shown = False
1066     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
1068     Set titleBlock = packageSheetObject.TitleBlock
1069     If Err.Number <> 0 Then
1070         Err.Clear
1071         Set titleBlock = Nothing
    End If
1073     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1075         notes = titleBlock.GetNotes()
1076         If Err.Number <> 0 Then
1077             Err.Clear
1078             notes = Empty
        End If
    End If
1081     On Error GoTo 0
1082     If Not titleBlock Is Nothing Then
1083         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1085         For Each key In packageTitle.Keys
1086             found = False
1087             If IsArray(notes) Then
1088                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1090                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1093             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1097     For Each key In packageTitle.Keys
1098         If Len(names) > 0 Then names = names & ", "
1099         names = names & CStr(key)
    Next key
1101     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1103         RecordMitigation "title-block-property-only", True, True
1104         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1105         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1107         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1112     PackageCount = 9
End Function

Private Function PackageId(ByVal index As Long) As String
1116     Select Case index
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
1130     Select Case index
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
1145     Select Case index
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
1159     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1164     Select Case index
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
1178     Select Case index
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
1192     PackageStart "F04a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1193     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1194     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1195     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1196     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1197     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1198     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1199     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1200     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1201     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1202     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1203     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1207     PackageProperty "Title", "F04a drawing"
1208     PackageProperty "DrawnBy", "Fixture Builder"
1209     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1213     PackageStart "D04a", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1214     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1215     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1216     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1217     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1218     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1219     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1220     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1221     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1222     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1223     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1227     PackageProperty "Title", "D04a drawing"
1228     PackageProperty "DrawnBy", "Fixture Builder"
1229     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1233     PackageStart "D06a", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1234     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1235     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1236     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1237     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1238     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1239     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1240     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1241     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1242     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1243     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1244     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1248     PackageProperty "Title", "D06a drawing"
1249     PackageProperty "DrawnBy", "Fixture Builder"
1250     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1254     PackageStart "P03a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1255     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1256     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1257     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1258     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1259     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1260     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1261     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1262     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1263     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1264     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1265     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1269     PackageProperty "Title", "P03a drawing"
1270     PackageProperty "DrawnBy", "Fixture Builder"
1271     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1275     PackageStart "P03b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1276     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1277     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1278     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1279     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1280     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1281     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1282     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1283     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1284     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1285     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1286     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1290     PackageProperty "Title", "P03b drawing"
1291     PackageProperty "DrawnBy", "Fixture Builder"
1292     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1296     PackageStart "P07a", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1297     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1298     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1299     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1300     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1301     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1302     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1303     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1304     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1305     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1306     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1307     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1308     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1312     PackageProperty "Title", "P07a drawing"
1313     PackageProperty "DrawnBy", "Fixture Builder"
1314     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1318     PackageStart "P08a", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1319     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1320     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1321     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1322     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1323     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1324     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1325     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1326     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1327     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1328     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1332     PackageProperty "Title", "P08a drawing"
1333     PackageProperty "DrawnBy", "Fixture Builder"
1334     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1338     PackageStart "P06a", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1339     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1340     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1341     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1342     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1343     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1344     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1345     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1346     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1347     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1348     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1349     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1353     PackageProperty "Title", "P06a drawing"
1354     PackageProperty "DrawnBy", "Fixture Builder"
1355     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1359     PackageStart "P06b", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1360     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1361     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1362     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1363     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1364     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1365     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1366     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1367     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1368     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1369     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1370     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1374     PackageProperty "Title", "P06b drawing"
1375     PackageProperty "DrawnBy", "Fixture Builder"
1376     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
1380     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
1386     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
1388     parent = fs.GetParentFolderName(path)
1389     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
1391     fs.CreateFolder path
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
1405     On Error Resume Next
1406     If variable = "MYDOCUMENTS" Then
    stepLabel = currentIdentity & ": EnvText SpecialFolders"
1408         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
    stepLabel = currentIdentity & ": EnvText ExpandEnvironmentStrings"
1411         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
1412         If value = "%" & variable & "%" Then value = ""
    End If
1414     If Err.Number <> 0 Then value = ""
1415     Err.Clear
1416     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
1421     pub = Replace(EnvText("PUBLIC"), "/", "\")
1422     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
1423         pub = Left$(pub, Len(pub) - 1)
    Loop
1425     If Len(pub) = 0 Then
1426         result = "C:\FixtureBuilder"
    Else
1428         result = pub & "\Documents\FixtureBuilder"
    End If
1430     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
1434     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. These files stay private unless you choose CC0; to avoid this, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
1442     inside = (Len(user) >= 3)
1443     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
1444     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
1448     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
1454     If Len(needle) > 0 Then
1455         pos = InStr(1, text, needle, vbBinaryCompare)
1456         Do While pos > 0 And Not found
1457             before = ""
1458             after = ""
1459             If pos > 1 Then before = Mid$(text, pos - 1, 1)
1460             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
1461             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
1462             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
1465     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
1470     If Len(needle) > 0 Then hit = (part = needle)
1471     If Len(needle) > 0 And Not hit Then
1472         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
1474     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
1479     p = LCase$(Replace(Trim$(path), "/", "\"))
1480     Do While Len(p) > 0 And Right$(p, 1) = "\"
1481         p = Left$(p, Len(p) - 1)
    Loop
1483     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
1487     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
1492     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
1493     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
1497     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
1504     t = Trim$(path)
1505     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
1515     p = NormalPath(path)
1516     profile = NormalPath(EnvText("USERPROFILE"))
1517     names(0) = LCase$(EnvText("USERNAME"))
1518     names(1) = LeafOf(profile)
1519     machines(0) = LCase$(EnvText("COMPUTERNAME"))
1520     machines(1) = LCase$(EnvText("USERDOMAIN"))
1521     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
1522     roots(0) = NormalPath(EnvText("OneDrive"))
1523     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
1524     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
1525     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
1526     parts = Split(p, "\")
1527     If identity Then
1528         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
1530     If Len(why) = 0 And identity Then
1531         For k = 0 To 3
1532             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
1535     If Len(why) = 0 And identity Then
1536         For k = 0 To 1
1537             If Len(names(k)) > 0 Then
1538                 For i = 0 To UBound(parts)
1539                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
1544     If Len(why) = 0 And identity Then
1545         For k = 0 To 2
1546             For i = 0 To UBound(parts)
1547                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
1551     If Len(why) = 0 And identity Then
1552         For i = 0 To UBound(parts)
1553             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
1556     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
1557     If Len(why) = 0 Then
1558         For i = 0 To UBound(parts) - 1
1559             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
1564     If Len(why) = 0 Then
1565         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
1567     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
1572     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
1573     If Len(why) = 0 Then
1574         PersonalPathReason = ""
    Else
1576         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
1582     why = PersonalWhy(path, True)
1583     If Len(why) = 0 Then
1584         PersonalTemplateReason = ""
    Else
1586         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
1594     For i = 1 To Len(text)
1595         ch = Mid$(text, i, 1)
1596         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
1597         result = result & ch
    Next i
1599     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
1604     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
1610     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
1616     result = text
1617     If Len(needle) > 0 Then
1618         If NameInsideComponents(LCase$(needle)) Then
    stepLabel = currentIdentity & ": ScrubNeedle Pattern"
1620             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
    stepLabel = currentIdentity & ": ScrubNeedle Replace"
1622             result = regex.Replace(result, "$1" & marker)
        Else
    stepLabel = currentIdentity & ": ScrubNeedle Pattern"
1625             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
    stepLabel = currentIdentity & ": ScrubNeedle Replace"
1627             result = regex.Replace(result, "$1" & marker)
        End If
    End If
1630     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
1641     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
1642     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
1643     result = text
1644     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PrivacyScrub Global"
1646     regex.Global = True
    stepLabel = currentIdentity & ": PrivacyScrub IgnoreCase"
1648     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1650     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1652     result = regex.Replace(result, "$1<user>$2<path>")
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1654     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1656     result = regex.Replace(result, "$1<user>")
1657     roots(0) = EnvText("USERPROFILE")
1658     roots(1) = EnvText("OneDrive")
1659     roots(2) = EnvText("OneDriveCommercial")
1660     roots(3) = EnvText("MYDOCUMENTS")
1661     roots(4) = EnvText("OneDriveConsumer")
1662     For k = 0 To 4
1663         If Len(roots(k)) > 0 Then
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1665             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1667             result = regex.Replace(result, "<user>$1<path>")
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1669             regex.Pattern = RootPattern(roots(k))
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1671             result = regex.Replace(result, "<user>")
        End If
    Next k
1674     names(0) = EnvText("USERNAME")
1675     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
1677     If Len(names(1)) > Len(names(0)) Then
1678         swap = names(0)
1679         names(0) = names(1)
1680         names(1) = swap
    End If
1682     machines(0) = EnvText("COMPUTERNAME")
1683     machines(1) = EnvText("USERDOMAIN")
1684     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
1685     For k = 0 To 1
1686         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
1688     For k = 0 To 2
1689         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
    stepLabel = currentIdentity & ": PrivacyScrub Pattern"
1692     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    stepLabel = currentIdentity & ": PrivacyScrub Replace"
1694     result = regex.Replace(result, "$1<share>")
1695     PrivacyScrub = result
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
1700     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
1706     On Error Resume Next
1707     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
1709     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
1711     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
1712     If Err.Number <> 0 Then ZipReady = False
1713     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
1719     On Error Resume Next
1720     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipErrorHead FileExists"
1722     If fs.FileExists(errorFile) Then
    stepLabel = currentIdentity & ": ZipErrorHead OpenTextFile"
1724         Set stream = fs.OpenTextFile(errorFile, 1)
    stepLabel = currentIdentity & ": ZipErrorHead ReadAll"
1726         text = stream.ReadAll
    stepLabel = currentIdentity & ": ZipErrorHead Close"
1728         stream.Close
    End If
1730     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
1731     If Len(text) > 300 Then text = Left$(text, 300)
1732     If Len(text) = 0 Then text = "no error text"
1733     ZipErrorHead = PrivacyScrub(text)
1734     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
1740     On Error Resume Next
1741     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1743     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
1745     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
1746     Err.Clear
End Sub

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
1753     ZipRemoveOld folder
1754     quotedFolder = Replace(folder, "'", "''")
1755     quotedZip = Replace(folder & ".zip", "'", "''")
1756     quotedError = Replace(errorFile, "'", "''")
1757     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
1761     code = CreateObject("WScript.Shell").Run(command, 0, True)
1762     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
1764     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
1772     On Error GoTo Failed
1773     zipPath = folder & ".zip"
1774     Set fs = CreateObject("Scripting.FileSystemObject")
1775     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
1777     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
1779     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
1781     stream.Close
1782     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1784     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1786     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
1788     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
1790     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
1791     started = Now
1792     lastSize = -1
1793     Do While DateDiff("s", started, Now) < 120
1794         pause = Timer + 0.25
1795         Do While Timer >= pause - 0.25 And Timer < pause
1796             DoEvents
        Loop
1798         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
1800         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
1802         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
1804             Set innerSpace = zipSpace.Items.Item(0).GetFolder
1805             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
1807                 If innerSpace.Items.Count >= wanted And size > 22 Then
1808                     If size = lastSize Then steady = steady + 1 Else steady = 0
1809                     If steady >= 8 Then
1810                         complete = True
1811                         Exit Do
                    End If
                End If
            End If
        End If
1816         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
1819     ZipWithShell = complete And ZipReady(zipPath)
1820     Exit Function
Failed:
1822     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
1828     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
1830         If mitigations.Exists(CStr(itemName)) Then
1831             If Len(text) > 0 Then text = text & " "
1832             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1835     ZipMitigationLine = "mitigations: " & text
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String
1844     zipPath = folder & ".zip"
1845     errorFile = folder & "-zip-error.txt"
1846     On Error Resume Next
1847     ZipRemoveOld folder
1848     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
1849     Err.Clear
1850     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
1851     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
1853     app.CloseAllDocuments True
1854     Err.Clear
1855     If ZipPowerShell(folder, errorFile) Then
1856         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
1857         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
1858         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
1859         MakeZip = True: Exit Function
    End If
1861     Err.Clear
1862     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
1863     RecordMitigation "zip-shell-application", True, True
1864     If ZipWithShell(folder) Then
1865         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
1866         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
1867         MakeZip = True
    Else
1869         Err.Clear
1870         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
1872     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
1877     needle = """status"":" & Quote(status) & ",""error"""
1878     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
1884     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
1885     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
1890     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
1892     TryTopologySelect = topology.Select4(appendSelection, data)
1893     Exit Function
Failed:
1895     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
1900     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
1901     mitigations(itemName) = mitigations(itemName) + 1
1902     If primaryFailed Then
1903         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
1904         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
1905         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
1911     For Each itemName In mitigations.Keys
1912         If Len(entries) > 0 Then entries = entries & " "
1913         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
1914         If primaryFailures.Exists(itemName) Then
1915             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
1918     If Len(entries) = 0 Then entries = "none"
1919     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
1924     For Each itemName In mitigations.Keys
1925         If Len(entries) > 0 Then entries = entries & ","
1926         counts = "{""count"":" & CStr(mitigations(itemName))
1927         If primaryFailures.Exists(itemName) Then
1928             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
1930         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
1932     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
1937     Set fs = CreateObject("Scripting.FileSystemObject")
1938     If Len(tried) > 0 Then tried = tried & "; "
1939     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
1941     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
1948     Set fs = CreateObject("Scripting.FileSystemObject")
1949     Select Case kind
        Case "part"
1951             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
1953             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
1955             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
1957     If Len(override) > 0 Then
1958         candidate = TryTemplate(override, tried)
1959         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1962     defaultTemplate = app.GetUserPreferenceStringValue(preference)
1963     If Len(defaultTemplate) > 0 Then
1964         candidate = TryTemplate(defaultTemplate, tried)
1965         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
1968     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
1970     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1972     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1974     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1976     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
1978     extension = fs.GetExtensionName(filename)
1979     For Each folder In Split(folders, ";")
1980         folder = Trim$(CStr(folder))
1981         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1983             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
1984             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1986             match = fs.BuildPath(folder, "*." & extension)
1987             If Len(tried) > 0 Then tried = tried & "; "
1988             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
1990             If fs.FolderExists(folder) Then
1991                 match = Dir$(match)
1992                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
1994                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
1995                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
1996                     match = Dir$()
                Loop
            End If
        End If
    Next folder
2001     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
2005     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
2011     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
2012     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
2013     ExportGuard path
2014     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    ' Right after SolidWorks writes a DXF or a PDF the builder made: a DXF is text and is scrubbed like one; a PDF is scanned for the names (not
    ' rewritten). A PDF with a name in it, a file over 4 MB (too large to check) or one that cannot be read is deleted and the row fails. The
    ' .sld* files are compressed and are not scanned (the stamp in them is documented); a STEP file has its own guard.
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
2022     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
2024     ext = LCase$(fs.GetExtensionName(path))
2025     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
2027     If Not fs.FileExists(path) Then Exit Sub
2028     On Error Resume Next
2029     If ext = "dxf" Then
2030         text = SweepRead(path)
2031         If Err.Number = 0 Then
2032             cleaned = PrivacyScrub(text)
2033             If cleaned <> text Then SweepWrite path, cleaned
        End If
    ElseIf StrayHasNeedle(path) Then
2036         problem = "carried a personal name"
    End If
2038     If Err.Number <> 0 Then
2039         problem = "could not be checked"
2040         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
2042     Err.Clear
2043     On Error GoTo 0
2044     If Len(problem) > 0 Then
2045         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
2046         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
2053     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
2055     value = CStr(doc.SummaryInfo(field))
2056     If Err.Number <> 0 Then
2057         Err.Clear
2058         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
2060         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
2062         result = NEUTRAL_VALUE
    Else
2064         result = "set by SolidWorks (redacted)"
    End If
2066     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
2071     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
2077     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
2082     For field = 2 To 5
2083         status = SummaryStatus(field)
2084         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
2090     labels = Array("author", "keywords", "comment", "savedby")
2091     For field = 2 To 5
2092         status = rbStatus(field)
2093         If Len(status) = 0 Then status = "not read"
2094         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
2096     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
2102     If launched Then
2103         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
2105         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
2107         note = "user name notice: shown, answer OK"
    End If
2109     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
2114     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepText Type"
2116     stream.Type = 2
    stepLabel = currentIdentity & ": SweepText Charset"
2118     stream.Charset = charset
    stepLabel = currentIdentity & ": SweepText Open"
2120     stream.Open
    stepLabel = currentIdentity & ": SweepText LoadFromFile"
2122     stream.LoadFromFile path
    stepLabel = currentIdentity & ": SweepText ReadText"
2124     text = stream.ReadText
    stepLabel = currentIdentity & ": SweepText Close"
2126     stream.Close
2127     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
2133     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepReencodes Type"
2135     stream.Type = 2
    stepLabel = currentIdentity & ": SweepReencodes Charset"
2137     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": SweepReencodes Open"
2139     stream.Open
    stepLabel = currentIdentity & ": SweepReencodes WriteText"
2141     stream.WriteText text
    stepLabel = currentIdentity & ": SweepReencodes Position"
2143     stream.Position = 0
    stepLabel = currentIdentity & ": SweepReencodes Type"
2145     stream.Type = 1
    stepLabel = currentIdentity & ": SweepReencodes Position"
2147     stream.Position = 3
    stepLabel = currentIdentity & ": SweepReencodes Read"
2149     again = stream.Read
    stepLabel = currentIdentity & ": SweepReencodes Close"
2151     stream.Close
2152     same = (UBound(again) = UBound(bytes))
2153     If same Then
2154         For i = 0 To UBound(bytes)
2155             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
2158     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
2166     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepRead Type"
2168     stream.Type = 1
    stepLabel = currentIdentity & ": SweepRead Open"
2170     stream.Open
    stepLabel = currentIdentity & ": SweepRead LoadFromFile"
2172     stream.LoadFromFile path
    stepLabel = currentIdentity & ": SweepRead Size"
2174     size = stream.Size
2175     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
2176     If size = 0 Then
    stepLabel = currentIdentity & ": SweepRead Close"
2178         stream.Close
2179         sweepEncoding = "utf-8"
2180         SweepRead = ""
2181         Exit Function
    End If
    stepLabel = currentIdentity & ": SweepRead Read"
2184     bytes = stream.Read
    stepLabel = currentIdentity & ": SweepRead Close"
2186     stream.Close
2187     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
2188         sweepEncoding = "utf-16-le-bom"
2189         SweepRead = SweepText(path, "unicode")
2190         Exit Function
    End If
2192     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
2193         sweepEncoding = "utf-16-be-bom"
2194         SweepRead = SweepText(path, "unicodeFFFE")
2195         Exit Function
    End If
2197     If size >= 3 Then
2198         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
2199             sweepEncoding = "utf-8-bom"
2200             SweepRead = SweepText(path, "utf-8")
2201             Exit Function
        End If
    End If
2204     For i = 0 To UBound(bytes)
2205         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
2207     text = SweepText(path, "utf-8")
2208     If SweepReencodes(text, bytes) Then
2209         sweepEncoding = "utf-8"
2210         SweepRead = text
2211         Exit Function
    End If
2213     sweepEncoding = "ansi"
2214     channel = FreeFile
2215     Open path For Binary Access Read As #channel
2216     text = Space$(LOF(channel))
2217     Get #channel, , text
2218     Close #channel
2219     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
2225     Select Case sweepEncoding
        Case "utf-8"
2227             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
2229             Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": SweepWrite Type"
2231             stream.Type = 2
2232             If sweepEncoding = "utf-16-le-bom" Then
    stepLabel = currentIdentity & ": SweepWrite Charset"
2234                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
    stepLabel = currentIdentity & ": SweepWrite Charset"
2237                 stream.Charset = "unicodeFFFE"
            Else
    stepLabel = currentIdentity & ": SweepWrite Charset"
2240                 stream.Charset = "utf-8"
            End If
    stepLabel = currentIdentity & ": SweepWrite Open"
2243             stream.Open
    stepLabel = currentIdentity & ": SweepWrite WriteText"
2245             stream.WriteText text
    stepLabel = currentIdentity & ": SweepWrite SaveToFile"
2247             stream.SaveToFile path, 2
    stepLabel = currentIdentity & ": SweepWrite Close"
2249             stream.Close
        Case Else
2251             Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": SweepWrite FileExists"
2253             If fs.FileExists(path) Then fs.DeleteFile path, True
2254             channel = FreeFile
2255             Open path For Binary Access Write As #channel
2256             Put #channel, , text
2257             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
2264     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": ReadLatin1 Type"
2266     stream.Type = 2
    stepLabel = currentIdentity & ": ReadLatin1 Charset"
2268     stream.Charset = "iso-8859-1"
    stepLabel = currentIdentity & ": ReadLatin1 Open"
2270     stream.Open
    stepLabel = currentIdentity & ": ReadLatin1 LoadFromFile"
2272     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadLatin1 Size"
2274     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
    stepLabel = currentIdentity & ": ReadLatin1 ReadText"
2276     text = stream.ReadText
    stepLabel = currentIdentity & ": ReadLatin1 Close"
2278     stream.Close
2279     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
2285     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": BytesAsLatin1 Type"
2287     stream.Type = 2
    stepLabel = currentIdentity & ": BytesAsLatin1 Charset"
2289     stream.Charset = charset
    stepLabel = currentIdentity & ": BytesAsLatin1 Open"
2291     stream.Open
    stepLabel = currentIdentity & ": BytesAsLatin1 WriteText"
2293     stream.WriteText text
    stepLabel = currentIdentity & ": BytesAsLatin1 Position"
2295     stream.Position = 0
    stepLabel = currentIdentity & ": BytesAsLatin1 Type"
2297     stream.Type = 1
2298     If charset = "utf-8" Then skip = 3
2299     If charset = "unicode" Then skip = 2
    stepLabel = currentIdentity & ": BytesAsLatin1 Position"
2301     stream.Position = skip
    stepLabel = currentIdentity & ": BytesAsLatin1 Size"
2303     If stream.Size > skip Then
    stepLabel = currentIdentity & ": BytesAsLatin1 Read"
2305         bytes = stream.Read
2306         For i = 0 To UBound(bytes)
2307             result = result & ChrW(bytes(i))
        Next i
    End If
    stepLabel = currentIdentity & ": BytesAsLatin1 Close"
2311     stream.Close
2312     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
2318     ok = True
2319     For i = 1 To Len(text)
2320         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
2322     If ok Then
2323         For i = 1 To Len(text)
2324             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
2327     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
2333     For code = 65 To 90
2334         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
2336     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
2344     unit = 1
2345     If wide Then unit = 2
2346     If Len(needle) > 0 Then
2347         pos = InStr(1, data, needle, vbBinaryCompare)
2348         Do While pos > 0 And Not found
2349             before = ""
2350             after = ""
2351             If pos > unit Then before = Mid$(data, pos - unit, 1)
2352             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
2353             If word Then
2354                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
2356                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
2358             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
2361     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
2369     data = AsciiLower(ReadLatin1(path, 4194304))
2370     words(0) = EnvText("USERNAME")
2371     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
2372     words(2) = EnvText("COMPUTERNAME")
2373     words(3) = EnvText("USERDOMAIN")
2374     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
2375     For k = 0 To 4
2376         word = words(k)
2377         If Len(word) > 0 Then
2378             isWord = NameInsideComponents(LCase$(word))
2379             forms(0) = word
2380             forms(1) = LCase$(word)
2381             forms(2) = UCase$(word)
2382             For f = 0 To 2
2383                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
2384                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
2385                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
2386                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
2388                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
2393     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
2398     For attempt = 1 To 3
2399         If Not done Then
2400             On Error Resume Next
2401             Err.Clear
    stepLabel = currentIdentity & ": SweepDelete FileExists"
2403             If fs.FileExists(path) Then fs.DeleteFile path, True
    stepLabel = currentIdentity & ": SweepDelete FileExists"
2405             done = (Err.Number = 0 And Not fs.FileExists(path))
2406             Err.Clear
2407             On Error GoTo 0
        End If
    Next attempt
2410     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
2415     For attempt = 1 To 3
2416         If Not done Then
2417             On Error Resume Next
2418             Err.Clear
    stepLabel = currentIdentity & ": SweepTruncate CreateTextFile" & " " & apiInputs & " " & callInputs
2420             fs.CreateTextFile(path, True).Close
2421             done = (Err.Number = 0)
2422             Err.Clear
2423             On Error GoTo 0
        End If
    Next attempt
2426     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
2430     If Len(notes) > 0 Then notes = notes & " | "
2431     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
2440     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
2441     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
2442     why = "stray file, name found"
2443     On Error Resume Next
2444     hit = StrayHasNeedle(path)
2445     If Err.Number <> 0 Then
2446         hit = True
2447         why = "stray file, unreadable"
2448         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
2450     Err.Clear
2451     On Error GoTo 0
2452     If Not hit Then Exit Sub
2453     If SweepDelete(fs, path) Then
2454         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
2456         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
2458         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
    stepLabel = currentIdentity & ": SweepFile GetFileName"
2467     fileName = fs.GetFileName(path)
    stepLabel = currentIdentity & ": SweepFile GetExtensionName"
2469     ext = LCase$(fs.GetExtensionName(path))
2470     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
2471         If Not SweepDelete(fs, path) Then
2472             If SweepTruncate(fs, path) Then
2473                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
2475                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
2478         Exit Sub
    End If
2480     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
2481         SweepStray fs, path, fileName, ext, notes
2482         Exit Sub
    End If
2484     For attempt = 1 To 3
2485         If Not done Then
2486             On Error Resume Next
2487             Err.Clear
2488             text = SweepRead(path)
2489             If Err.Number = 0 Then
2490                 cleaned = PrivacyScrub(text)
2491                 If cleaned <> text Then SweepWrite path, cleaned
            End If
2493             done = (Err.Number = 0)
2494             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
2495             Err.Clear
2496             On Error GoTo 0
        End If
    Next attempt
2499     If done Then Exit Sub
2500     reason = "unreadable"
2501     If capped Then reason = "too large to check (over 4 MB)"
2502     sweepEmptiedCount = sweepEmptiedCount + 1
2503     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
2504     sweepEmptied = sweepEmptied & fileName
2505     If SweepTruncate(fs, path) Then
2506         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
2508         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
2510         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
2516     sweepListFailed = True
2517     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
2518     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
2523     On Error Resume Next
2524     Err.Clear
    stepLabel = currentIdentity & ": SweepFolder GetFolder"
2526     Set here = fs.GetFolder(dirPath)
    stepLabel = currentIdentity & ": SweepFolder Files"
2528     If Err.Number = 0 Then Set children = here.Files
2529     If Err.Number = 0 Then
2530         For Each item In children
    stepLabel = currentIdentity & ": SweepFolder Path"
2532             list = list & item.Path & vbLf
        Next item
    End If
2535     If Err.Number <> 0 Then SweepListFailure dirPath, notes
2536     entries = Split(list, vbLf)
2537     For i = 0 To UBound(entries)
2538         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
2540     list = ""
    stepLabel = currentIdentity & ": SweepFolder SubFolders"
2542     If Not here Is Nothing Then Set children = here.SubFolders
2543     If Err.Number = 0 And Not here Is Nothing Then
2544         For Each item In children
    stepLabel = currentIdentity & ": SweepFolder Path"
2546             list = list & item.Path & vbLf
        Next item
    End If
2549     If Err.Number <> 0 Then SweepListFailure dirPath, notes
2550     entries = Split(list, vbLf)
2551     For i = 0 To UBound(entries)
2552         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
2559     Set fs = CreateObject("Scripting.FileSystemObject")
2560     SweepFolder fs, folder, notes
    stepLabel = currentIdentity & ": PrivacySweep FolderExists"
2562     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
2563     If sweepAnsiSkipped Then
2564         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
2565         sweepAnsiSkipped = False
    End If
2567     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2575     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2577     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2579     doc.SummaryInfo(4) = ""
2580     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2582     doc.SummaryInfo(5) = NEUTRAL_VALUE
2583     Err.Clear
2584     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
2586     Set manager = doc.Extension.CustomPropertyManager("")
2587     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
2589         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
2591         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
2594     configs = doc.GetConfigurationNames()
2595     If Not IsEmpty(configs) Then
2596         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
2598             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
2599             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
2601                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
2603                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
2611     text = Replace(text, "\", "\\")
2612     text = Replace(text, Chr$(34), "\" & Chr$(34))
2613     text = Replace(text, vbCr, "\r")
2614     text = Replace(text, vbLf, "\n")
2615     text = Replace(text, vbTab, "\t")
2616     For code = 0 To 31
2617         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
2619     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
2624     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
2625     Set regex = CreateObject("VBScript.RegExp")
2626     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
2630     text = PrivacyScrub(text)
2631     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
2632     text = regex.Replace(text, "<path>")
2633     regex.Pattern = "\\\\[^\s""']+"
2634     text = regex.Replace(text, "<path>")
2635     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
2636     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
2641     Set stream = CreateObject("ADODB.Stream")
2642     stream.Type = 2
2643     stream.Charset = "utf-8"
2644     stream.Open
2645     stream.WriteText text
2646     stream.Position = 0
2647     stream.Type = 1
2648     stream.Position = 3
2649     Set binaryStream = CreateObject("ADODB.Stream")
2650     binaryStream.Type = 1
2651     binaryStream.Open
2652     stream.CopyTo binaryStream
2653     binaryStream.SaveToFile path, 2
2654     binaryStream.Close
2655     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
2661     If Not replayingPicks Then RememberPick entity, appendSelection, mark
2662     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
2664     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
2666     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
2669     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
2671     If TypeOf entity Is SldWorks.SketchSegment Then
2672         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
2674         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
2676         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
2680         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
2681         selected = TryTopologySelect(topology, appendSelection, data)
2682         afterSelect = before
2683         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
2685             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
2686             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
2687             If Select4Grew(appendSelection, before, afterSelect) Then
2688                 RecordMitigation "select4-false-but-selected", True
2689                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
2690                 selected = True
            End If
        End If
2693         If Not selected Then
2694             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
2696             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
2697                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
2699             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
2706     If Not appendSelection Then pickCount = 0
2707     If pickCount < 0 Then Exit Sub
2708     If pickCount > 3 Then
2709         pickCount = -1
2710         Exit Sub
    End If
2712     Set pickEntities(pickCount) = entity
2713     pickAppends(pickCount) = appendSelection
2714     pickMarks(pickCount) = mark
2715     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
2721     If appendSelection Then
2722         Select4Grew = (after = before + 1)
    Else
2724         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
2733     If Not appendSelection Then Exit Function
2734     RecordMitigation "multiselect2-append-count", True
2735     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
2736     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
2737     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
2738     If after <> before + 1 Then Exit Function
2739     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
2740     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
2746     If Not IsArray(matrix) Then Exit Function
2747     first = LBound(matrix)
2748     If UBound(matrix) - first < 12 Then Exit Function
2749     For i = 0 To 12
2750         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
2752     For i = 0 To 2
2753         For j = 0 To 2
2754             dot = 0#
2755             For k = 0 To 2
2756                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
2758             expected = 0#
2759             If i = j Then expected = 1#
2760             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
2763     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
2769     first = LBound(matrix)
2770     scaleFactor = CDbl(matrix(first + 12))
2771     For j = 0 To 2
2772         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
2774     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
2779     For i = LBound(values) To UBound(values)
2780         If i > LBound(values) Then text = text & ","
2781         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
2783     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
2787     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
2797     matrix = view.ModelToViewTransform.ArrayData
2798     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
2799     first = LBound(matrix)
2800     For i = 0 To 5
2801         ones = 0
2802         zeros = 0
2803         For j = 0 To 2
2804             If i < 3 Then
2805                 value = CDbl(matrix(first + 3 * i + j))
            Else
2807                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
2809             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
2810             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
2812         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
2814     For i = 0 To 2
2815         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
2822     first = LBound(matrix)
2823     For j = 0 To 2
2824         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
2826     For i = 0 To 2
2827         For j = 0 To 2
2828             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2831     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
2837     first = LBound(matrix)
2838     For i = 0 To 2
2839         For j = 0 To 2
2840             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
2843     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
2847     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
2855     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
2860     For i = 0 To 2
2861         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
2863     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
2869     stored = record(key)
2870     If convert = 0 Then
2871         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
2873         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails.
    Dim matrix As Variant, raw As Variant, entity As Variant, curve As Object, found As Collection, record As Object
    Dim parameters As Variant, convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
2884     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
2886     matrix = view.ModelToViewTransform.ArrayData
2887     drop = ViewDrop(view)
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
2889     raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
2890     If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
2891     Set found = New Collection
2892     For Each entity In raw
    stepLabel = currentIdentity & ": DrawingEdges GetCurve"
2894         Set curve = entity.GetCurve()
2895         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": DrawingEdges IsLine"
2897             If curve.IsLine() Then
2898                 Set record = CreateObject("Scripting.Dictionary")
2899                 record("kind") = "line"
2900                 Set record("entity") = entity
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
2902                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges GetPoint"
2904                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": DrawingEdges Add"
2906                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": DrawingEdges CircleParams"
2909                 parameters = curve.CircleParams
2910                 Set record = CreateObject("Scripting.Dictionary")
2911                 record("kind") = "circle"
2912                 Set record("entity") = entity
2913                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
2915                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
2916                 record("radius") = CDbl(parameters(6))
2917                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": DrawingEdges Add"
2919                 found.Add record
            End If
        End If
    Next entity
    stepLabel = currentIdentity & ": DrawingEdges Count"
2924     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
2925     chosen = -1
2926     For convert = 0 To 1
2927         ok = True
2928         For Each record In found
2929             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
2930             If record("kind") = "line" Then
2931                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
2934         If ok Then
2935             chosen = convert
2936             Exit For
        End If
    Next convert
2939     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
2940     spaceName = IIf(chosen = 0, "model", "view")
2941     For Each record In found
2942         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
2943         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
2944         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
2947             axis = record("axis")
2948             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
2950             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
2951             If Abs(size - 1#) > 0.000001 Then
2952                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
2954                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
2956                 record("faceOn") = 0
            Else
2958                 record("faceOn") = -1
            End If
2960             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
2963     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
2969     For Each record In records
2970         If record("kind") = "line" Then
2971             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
2972                 Set PlanSingle = record
2973                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
2982     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
2984     For Each key In record.Keys
2985         If IsObject(record(key)) Then
2986             Set copy(key) = record(key)
        Else
2988             copy(key) = record(key)
        End If
    Next key
2991     copy("rung") = rung
2992     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
2998     For Each record In records
2999         If record("kind") = "circle" Then
3000             If record("faceOn") = 1 Then
3001                 centre = record("a")
3002                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
3004                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
3005                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3015     For Each record In records
3016         If record("kind") = "line" Then
3017             a = record("a")
3018             b = record("b")
3019             runX = b(0) - a(0)
3020             runY = b(1) - a(1)
3021             size = Sqr(runX * runX + runY * runY)
3022             If size > 0.000000001 Then
3023                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3024                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3025                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3026                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3027                         Set PlanLine = record
3028                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
3039     For Each record In records
3040         If record("kind") = "circle" Then
3041             If NearFlat(record("a"), point) Then
3042                 Set PlanReference = record
3043                 Exit Function
            End If
        End If
    Next record
3047     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
3054     For Each record In records
3055         If record("kind") = "circle" Then
3056             If record("faceOn") = 0 Then
3057                 centre = record("a")
3058                 axisFlat = record("flatAxis")
3059                 runX = point(0) - centre(0)
3060                 runY = point(1) - centre(1)
3061                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
3063                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
3064                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
3075     dx = second(0) - first(0)
3076     dy = second(1) - first(1)
3077     length = Sqr(dx * dx + dy * dy)
3078     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3079     Set lineRecord = PlanSingle(records, first, second)
3080     If Not lineRecord Is Nothing Then
3081         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3083         DimensionPlan.Add lineRecord
3084         Exit Function
    End If
3086     Set one = PlanReference(records, first, dx / length, dy / length)
3087     Set two = PlanReference(records, second, dx / length, dy / length)
3088     If Not one Is Nothing And Not two Is Nothing Then
3089         If Not one Is two Then
3090             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3092             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
3094             DimensionPlan.Add two
3095             Exit Function
        End If
    End If
3098     Set lineRecord = PlanDiameter(records, first, second, length)
3099     If Not lineRecord Is Nothing Then
3100         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3102         DimensionPlan.Add lineRecord
3103         Exit Function
    End If
3105     Set one = PlanRim(records, first, dx / length, dy / length)
3106     Set two = PlanRim(records, second, dx / length, dy / length)
3107     If one Is Nothing And two Is Nothing Then Exit Function
3108     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
3109     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
3110     If one Is Nothing Or two Is Nothing Then Exit Function
3111     If one("entity") Is two("entity") Then Exit Function
3112     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3114     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
3116     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3120     On Error GoTo Failed
3121     Pick entity, appendSelection, 0
3122     TryPick = True
3123     Exit Function
Failed:
3125     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3131     For Each record In plan
3132         If Len(kinds) > 0 Then kinds = kinds & "+"
3133         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
3136     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
3138     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
3140     doc.ClearSelection2 True
3141     Set pickView = view
3142     i = 0
3143     For Each record In plan
3144         If Not TryPick(record("entity"), i > 0) Then
3145             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
3147             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3148             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3150         i = i + 1
    Next record
3152     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
3154     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
3156     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
3158     Set display = doc.AddDimension2(textX, textY, 0#)
3159     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
3161     Set dimensionValue = display.GetDimension2(0)
3162     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
3164     measured = dimensionValue.SystemValue / 0.001
3165     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
3167     doc.ClearSelection2 True
3168     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3174     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
3176     Set view = drawingInterface.GetFirstView()
3177     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
3179         Set display = view.GetFirstDisplayDimension5()
3180         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
3182             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3183             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
3185             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
3187             If seen.Exists(key) Then
3188                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
3191                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
3194             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
3197         Set view = view.GetNextView()
    Loop
3199     For i = LBound(expected) To UBound(expected)
3200         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
3202         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3203         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
3205             seen.Remove key
        Else
3207             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
3211     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3212     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
3219     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
3221     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3222     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
3224     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3225     If Err.Number = 0 Then SaveFile path
3226     failureNumber = Err.Number
3227     failure = Err.Description
3228     failingStep = stepLabel
3229     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
3231     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3232     stepLabel = failingStep
3233     On Error GoTo 0
3234     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3235     stepLabel = currentIdentity & ": DXF file check"
3236     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
3238     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
3240     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
3242     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
