Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.12.10.1 (the drawings package). It opens the parts read-only and never writes into that folder.
' Privacy: the drawings go into a new folder in the builder's neutral output root (Public, Documents, FixtureBuilder), never beside a run in a personal
' folder, and the run folder it reads must itself be neutral, because a part keeps its own save path and a drawing keeps the part's. Same checks,
' notice, neutral summary fields, scrub and sweep as the builder (one text: PersonalPathReason, NoticeStep, PrivacyScrub, PrivacySweep).
' No PowerShell, no terminal: the zip is written by the macro itself.
Private Const swInputDimValOnCreate As Long = 10
Private Const swShowErrorsEveryRebuild As Long = 77
Private Const swWarnSaveUpdateErrors As Long = 329
Private Const swRebuildErrorAction As Long = 306
Private Const swContinueResponse_Stop As Long = 1
Private Const swDefaultTemplatePart As Long = 8
Private Const swDefaultTemplateAssembly As Long = 9
Private Const swDefaultTemplateDrawing As Long = 10
Private Const swFileLocationsDocumentTemplates As Long = 6
Private Const swDocASSEMBLY As Long = 2
Private Const swOpenDocOptions_Silent As Long = 1
Private Const swDocPART As Long = 1
Private Const swViewEntityType_Edge As Long = 1
Private Const swDxfVersion As Long = 0
Private Const swDxfFormat_R2000 As Long = 3
Private Const swViewEntityType_SilhouetteEdge As Long = 4
Private Const swDelete_Absorbed As Long = 2
Private Const swDetailingNoOptionSpecified As Long = 0
Private Const swOpenDocOptions_ReadOnly As Long = 2
Private Const swCustomInfoText As Long = 30
Private Const swCustomPropertyReplaceValue As Long = 2
Private Const swCustomInfoGetResult_NotPresent As Long = 1
Private Const swBomType_TopLevelOnly As Long = 2
Private Const swNumberingType_Detailed As Long = 1
Private Const swDetailingDimensionStandard As Long = 13
Private Const swUnitsLinear As Long = 47
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.12.10.1 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.12.10.1"
' The neutral value written into the summary fields SolidWorks lets a macro set (author, saved-by) before each save.
Private Const NEUTRAL_VALUE As String = "Fixture Builder"
' No PowerShell, no terminal: the zip is written by the macro itself.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Public\Documents\FixtureBuilder (C:\Users\Public\Documents\FixtureBuilder), a folder without a user name in it
' (created if missing). A folder inside a user profile or a OneDrive folder is refused: see PersonalPathReason. No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
' True brings the Desktop copy back.
Private Const COPY_ZIP_TO_DESKTOP As Boolean = False
' Time budget (2026.12.02.1): a recipe that has run this long is stopped at its next step (see BudgetCheck). VBA is single-threaded: a call that
' hangs inside SolidWorks cannot be interrupted, and the crash guard (inprogress.txt) still covers a hang that kills SolidWorks.
Private Const BUDGET_SECONDS As Long = 120
' Template search (2026.12.02.1): entries a recursive search of the template and SolidWorks folders may look at.
Private Const TEMPLATE_SEARCH_BUDGET As Long = 20000
Private app As Object
Private doc As Object
Private rbStatus(2 To 5) As String
Private sweepEncoding As String
Private sweepListFailed As Boolean
Private sweepAnsiSkipped As Boolean
Private sweepEmptied As String
Private sweepEmptiedCount As Long
Private privateRun As Boolean
Private privateKept As Boolean
Private pdfPrivateReason As String
Private nameHolds As Object
Private nameFound As Object
Private namesAllowed As Boolean
Private privateCount As Long
Private privateIds As String
Private privateStuck As String
Private scanTempDir As String
Private scanHelperStatus As String
Private scanTried As Boolean
Private pdfPhase As String
Private pdfSpots As String
Private pdfSpotScope As String
Private pdfFailure As String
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
Private mitigations As Object
Private primaryFailures As Object
Private fallbackSuccesses As Object
' Time budget: when the current recipe started (Timer), whether the budget is running, and the message once it has run out (kept for the rest of the
' recipe, so a retry ladder that swallowed the stop is stopped again at its next step). overBudgetUnits: recipes that went over budget in earlier
' runs or parts on this SolidWorks version and build (overbudget.txt), skipped unless run mode full.
' Templates: the answer per kind (once per run), the notes made before the run folder exists, the folder they go to, and the neutral output root (where a
' template the macro makes is saved).
Private templateCache As Object
Private templateNotes As String
Private templateLogFolder As String
Private templateRoot As String
Private needKinds As String
Private budgetStart As Double
Private budgetOn As Boolean
Private budgetTripped As String
Private sendPath As String
' PDF decode and inflate (in VBA, 2026.12.02.1): the deflate stream, its reading position and bit buffer, the output, and the two Huffman codes.
Private zlibIn() As Byte
Private zlibPos As Long
Private zlibEnd As Long
Private zlibBitBuf As Long
Private zlibBitCnt As Long
Private zlibOut() As Byte
Private zlibOutLen As Long
Private zlibLimit As Long
Private zlibLens(0 To 319) As Long
Private zlibLenCount(0 To 15) As Long
Private zlibLenSym(0 To 287) As Long
Private zlibDistCount(0 To 15) As Long
Private zlibDistSym(0 To 29) As Long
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
Private Const BOM_TEMPLATE As String = "bom-standard.sldbomtbt"
Private packageFolder As String
Private packageComponents As Variant
Private packageModelDoc As Object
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
    Dim noticeNote As String, sweepNotes As String, zipError As String, swept As Boolean, descendNote As String, personalNote As String, chosenFolder As String, hideNames As Boolean
166     On Error GoTo Fatal
167     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
170     target = PackageOutputRoot()
171     templateRoot = target
172     templateLogFolder = ""
173     templateNotes = ""
174     Set templateCache = CreateObject("Scripting.Dictionary")
175     finalMessage = PersonalPathReason(target)
176     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
    BudgetCheck
179     Set app = Application.SldWorks
180     Set fs = CreateObject("Scripting.FileSystemObject")
181     runFolder = PackageNewestRun(target)
182     If Not IsUnattended() Then
183         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
185     runFolder = Trim$(runFolder)
186     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
187         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
189     If Len(runFolder) = 0 Then
190         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
191         Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
194     finalMessage = PackageRunFolderReason(runFolder)
195     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
    BudgetCheck
198     If Not fs.FolderExists(runFolder) Then
199         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
200         GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
203     chosenFolder = runFolder
204     hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)
205     runFolder = PackageDescend(chosenFolder, descendNote, hideNames)
206     If Len(descendNote) > 0 Then
207         finalMessage = PackageRunFolderReason(runFolder)
208         If Len(finalMessage) > 0 Then GoTo Cleanup
        ' A personal run: no folder name in the log.
210         If Not hideNames Then
211             If Len(PersonalWhy(runFolder, True)) > 0 Then runFolder = PackageDescend(chosenFolder, descendNote, True)
        End If
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
216     finalMessage = PackageRunFolderNotice(runFolder, personalNote)
217     If Len(finalMessage) > 0 Then GoTo Cleanup
218     finalMessage = PackageTemplateRefusal()
219     If Len(finalMessage) > 0 Then GoTo Cleanup
220     finalMessage = PackageTemplateMissing()
221     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
223     noticeNote = NoticeStep(False)
224     If Len(noticeNote) = 0 Then
225         finalMessage = "Canceled at the user name notice. Nothing was drawn."
226         GoTo Cleanup
    End If
228     For i = 2 To 5
229         rbStatus(i) = ""
    Next i
231     sweepEmptied = ""
232     privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
233     Set nameHolds = CreateObject("Scripting.Dictionary")
234     Set nameFound = CreateObject("Scripting.Dictionary")
235     namesAllowed = False
236     privateKept = False
237     privateCount = 0
238     privateIds = ""
239     privateStuck = ""
240     sweepEmptiedCount = 0
241     sweepListFailed = False
242     sweepAnsiSkipped = False
243     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
246     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
247     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
250     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
253     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
254     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
257     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
260     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
261     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
264     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
    BudgetCheck
267     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
268     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
    BudgetCheck
271     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
    BudgetCheck
274     revision = app.RevisionNumber()
275     pieces = Split(revision, ".")
276     swMajor = CLng(pieces(0))
277     version = CStr(CLng(pieces(0)) + 1992)
278     build = "0"
279     If UBound(pieces) > 0 Then
280         build = pieces(1)
281         For i = 2 To UBound(pieces)
282             build = build & "-" & pieces(i)
        Next i
    End If
    ' The output folder is made when missing and must be writable (one small file made and deleted); if not, the run stops once with the fix.
286     finalMessage = PreflightOutput(fs, target)
287     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
289     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
292     folder = fs.BuildPath(target, outName)
293     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
    BudgetCheck
296     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
297         attempt = attempt + 1
298         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
301         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
    BudgetCheck
305     fs.CreateFolder folder
306     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
309     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
    BudgetCheck
312     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder)) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
313     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
314     TemplateFlush folder
315     PreflightRun folder, "drawing"
316     If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
317     If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
318     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
319     For i = 0 To PackageCount() - 1
320         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
323     NameFinish folder
324     If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
325     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
327     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
328     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
329     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
331     swept = True
332     sweepNotes = PrivacySweep(folder)
333     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
334     zipMade = False
335     If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)        ' a folder that could not be checked, or that still holds a private file, is never zipped
336     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
    BudgetCheck
339     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
340     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
    ' Only the zip that passed every check above is copied to the Desktop (a personal run's zip holds only results.json and the log; the -private files,
    ' the drawings and the PDFs are never copied); the file the person must send is that copy, else the zip where it is.
343     sendPath = ""
344     If zipMade Then sendPath = PlaceOnDesktop(folder)
345     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), sendPath, zipMade, folder)
347     AppendLog folder, "setup", "finish", 0, 0, FinishLogText(finishText, sendPath, folder & ".zip")
348     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
351     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
352     On Error Resume Next
353     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
354     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
355     Resume Cleanup
Cleanup:
357     On Error Resume Next
358     Err.Clear
359     If Len(scanTempDir) > 0 Then ScanTempRemove scanTempDir
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
361     If Len(folder) > 0 And Not swept Then
362         swept = True
363         sweepNotes = PrivacySweep(folder)
364         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
366     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
    BudgetCheck
369     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
370     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
371     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
374     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
375     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
376     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
379     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
380     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
381     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
384     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
385     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
386     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
388     If Len(finalMessage) > 0 Then
        ' The run stopped: say so, that nothing is zipped or sent, and where the log is (the folder is in the neutral root, never a personal one).
390         If Len(folder) > 0 Then finalMessage = finalMessage & vbLf & "The run stopped; there is no file to attach. The log is FixtureDrawings.log in " & folder
391         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
        ' Select the file to send (the Desktop copy, else the zip; the folder when no zip was made); its path is shown whole, the rest is scrubbed.
394         If Len(sendPath) > 0 Then
    stepLabel = currentIdentity & ": main Run"
    BudgetCheck
397             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & sendPath & """", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
    BudgetCheck
401             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
403         Err.Clear
404         MsgBox BoxText(finishText, sendPath), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
412     rootFolder = OUTPUT_FOLDER
413     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
414     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
415     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
421     If Not DriveRooted(runFolder) Then
422         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
430     note = ""
431     why = PersonalWhy(runFolder, True)
432     If Len(why) = 0 Then Exit Function
433     If IsUnattended() Then
434         note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
436         note = "run folder: personal (" & why & "); drawing anyway on OK"
437         Exit Function
    Else
439         note = "run folder: personal (" & why & "); cancelled"
    End If
441     PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
446     PackageCheckScope = "output folder and run folder"
447     If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageModelName() As String
    ' The assembly's own name (its file name without the extension): the one prefix a component name may carry and still be top-level.
    Dim fs As Object
453     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageModelName GetBaseName"
    BudgetCheck
456     PackageModelName = fs.GetBaseName(packagePart)
End Function

Private Function PackageModelFiles() As Variant
    ' The model file names the drawings need, one each (a model two drawings share counts once).
    Dim names() As String, total As Long, i As Long, k As Long, fileName As String, seen As Boolean
462     ReDim names(0 To PackageCount() - 1)
463     For i = 0 To PackageCount() - 1
464         fileName = PackageModel(i) & PackageExtension(i)
465         seen = False
466         For k = 0 To total - 1
467             If names(k) = fileName Then seen = True
        Next k
469         If Not seen Then
470             names(total) = fileName
471             total = total + 1
        End If
    Next i
474     ReDim Preserve names(0 To total - 1)
475     PackageModelFiles = names
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, names As Variant, i As Long
481     Set fs = CreateObject("Scripting.FileSystemObject")
482     names = PackageModelFiles()
483     For i = 0 To UBound(names)
    stepLabel = currentIdentity & ": PackageHeldCount FileExists"
    BudgetCheck
486         If fs.FileExists(folderPath & "\" & CStr(names(i))) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String, ByVal hide As Boolean) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String, shownOwn As String, shownInner As String
495     note = ""
496     PackageDescend = runFolder
497     If PackageHeldCount(runFolder) > 0 Then Exit Function
498     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageDescend GetFileName"
    BudgetCheck
501     ownName = fs.GetFileName(runFolder)
    stepLabel = currentIdentity & ": PackageDescend GetFolder"
    BudgetCheck
504     For Each child In fs.GetFolder(runFolder).SubFolders
        ' A junction or symbolic link (a reparse point) is never descended into.
    stepLabel = currentIdentity & ": PackageDescend Attributes"
    BudgetCheck
508         If (child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1) Then
509             matches = matches + 1
510             Set found = child
        End If
    Next child
513     If matches <> 1 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Path"
    BudgetCheck
516     If PackageHeldCount(found.Path) = 0 Then Exit Function
517     shownOwn = ownName
    stepLabel = currentIdentity & ": PackageDescend Name"
    BudgetCheck
520     shownInner = found.Name
521     If hide Then
522         shownOwn = "(personal, name not logged)"
523         shownInner = "(personal, name not logged)"
    End If
    stepLabel = currentIdentity & ": PackageDescend Name"
    BudgetCheck
527     If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
528         note = "run folder: " & shownOwn & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
530         note = "run folder: " & shownOwn & " holds no part files but one folder, " & shownInner & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    stepLabel = currentIdentity & ": PackageDescend Path"
    BudgetCheck
534     PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String, names As Variant
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
541     Set fs = CreateObject("Scripting.FileSystemObject")
542     names = PackageModelFiles()
543     For i = 0 To UBound(names)
544         fileName = CStr(names(i))
    stepLabel = currentIdentity & ": PackageHoldsText FileExists"
    BudgetCheck
547         If fs.FileExists(folderPath & "\" & fileName) Then
548             heldCount = heldCount + 1
549             If Len(held) > 0 Then held = held & ", "
550             held = held & fileName
        End If
552         If i < 2 Then wanted = wanted & fileName & ", "
    Next i
554     shown = held
555     If heldCount = 0 Then shown = wanted & "..."
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
    BudgetCheck
558     folderCount = fs.GetFolder(folderPath).SubFolders.Count
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
    BudgetCheck
561     otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
562     folderNoun = " folders"
563     If folderCount = 1 Then folderNoun = " folder"
564     fileNoun = " other files"
565     If otherCount = 1 Then fileNoun = " other file"
566     PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(UBound(names) + 1) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
572     On Error Resume Next
573     path = ResolveTemplate("drawing")
574     Err.Clear
575     On Error GoTo 0
576     If Len(path) > 0 Then
577         If Left$(path, 1) <> "<" Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
    End If
End Function

Private Function PackageTemplateMissing() As String
    ' "" or the message that stops the run at once: the drawing template is missing and SolidWorks' own new document cannot make one either.
    Dim path As String
584     needKinds = "drawing"
585     On Error Resume Next
586     path = ResolveTemplate("drawing")
587     If Err.Number <> 0 Then PackageTemplateMissing = Err.Description
588     Err.Clear
589     On Error GoTo 0
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
595     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
    BudgetCheck
598     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
    BudgetCheck
601     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
    BudgetCheck
604         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
605             If best Is Nothing Then
606                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
608                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
    BudgetCheck
614     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String, fs As Object
619     Set fs = CreateObject("Scripting.FileSystemObject")
620     noun = "drawings"
621     If total = 1 Then noun = "drawing"
622     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
624     If privateCount > 0 Then
    stepLabel = currentIdentity & ": FinishMessage GetBaseName"
    BudgetCheck
627         counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing", " drawings") & " (" & privateIds & ") " & IIf(privateCount = 1, "is", "are") & " in the folder " & fs.GetBaseName(zipPath) & "-private, in the shared Public Documents folder, which other users of this computer can read; " & _
            IIf(privateCount = 1, "it is", "they are") & " not in the zip and not published. " & IIf(privateCount = 1, "It carries", "They carry") & " a personal name or path (the run folder is personal, as you agreed)."
    End If
630     If Not privateRun Then counts = Replace(counts, "(the run folder is personal, as you agreed)", "(see the privacy option lines)")
631     counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
632     If Len(privateStuck) > 0 Then
633         FinishMessage = counts & vbLf & "The zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): " & privateStuck & "; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf sweepListFailed Then
635         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf zipMade And privateCount > 0 And made = privateCount Then
637         FinishMessage = counts & vbLf & "Nothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send." & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    ElseIf zipMade Then
639         FinishMessage = counts & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    Else
641         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
648     channel = FreeFile
649     Open folder & "\FixtureDrawings.log" For Append As #channel
650     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
653     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
662     On Error GoTo Failed
663     Set doc = Nothing
664     Set loadedDocs = Nothing
665     privateKept = False
666     attemptErrorsSaved = False
667     started = Timer
668     identity = PackageId(index)
669     currentIdentity = identity
670     currentFolder = folder
671     Set mitigations = CreateObject("Scripting.Dictionary")
672     Set primaryFailures = CreateObject("Scripting.Dictionary")
673     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
674     apiInputs = "": callInputs = ""
675     stepLabel = identity & ": preflight"
676     status = "failed"
677     files = "[]"
678     Set fs = CreateObject("Scripting.FileSystemObject")
679     Select Case PackageState(index)
        Case 1
681             status = "not_scripted"
682             message = PackageReason(index)
        Case Else
684             If major < 26 Then
685                 status = "not_scripted"
686                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
688                 status = "skipped"
689                 message = "the part file is not in this folder"
            Else
691                 AttemptPackage index, folder
692                 status = "ok"
693                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
694                 If privateRun Then
695                     NameHold identity & ".slddrw", "run folder held user name / profile folder", PersonalNameList(packageFolder)
696                     NameHold identity & ".pdf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
697                     NameHold identity & ".dxf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                End If
            End If
    End Select
701     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
704     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
705     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
706     status = "failed"
707     files = "[]"
708     Resume Finished
Finished:
710     On Error GoTo CleanupFailed
711     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
    BudgetCheck
714         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
    BudgetCheck
717         app.CloseDoc doc.GetTitle()
    End If
719     Set doc = Nothing
720     If Not loadedDocs Is Nothing Then
721         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
    BudgetCheck
724             app.CloseDoc CStr(title)
        Next title
    End If
727     Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
729     If status <> "ok" Then
730         removeFailed = PackageRemoveFiles(folder, identity)
731         If Len(removeFailed) > 0 Then
732             AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
733             If privateRun Or privateKept Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed         ' still in the zipped folder: no zip
734             If Len(message) > 0 Then message = message & "; then "
735             message = message & "removing the files failed: " & removeFailed
736             files = "[]"
        End If
    End If
739     On Error GoTo ReportFailed
740     elapsed = Timer - started
741     If elapsed < 0 Then elapsed = elapsed + 86400#
742     PackageRow identity, status, message, files, version, build, elapsed
743     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
744     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
747     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    ' A row that already has an error keeps it; the close failure is added after it, never in its place.
749     If Len(message) > 0 Then
750         message = message & "; then closing failed: " & failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    Else
752         message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    End If
754     status = "failed"
755     files = "[]"
756     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
759     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub NamePrivateCount(ByVal identity As String)
763     privateCount = privateCount + 1
764     privateIds = privateIds & IIf(Len(privateIds) > 0, ", ", "") & identity
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
769     priorRows = resultRows
770     If Len(priorRows) > 0 Then priorRows = priorRows & ","
771     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""setup"":{""name_opt_in"":" & IIf(namesAllowed, "true", "false") & "},""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "" & "}"
775     resultRows = priorRows & resultRow
776     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
782     Set fs = CreateObject("Scripting.FileSystemObject")
783     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
    BudgetCheck
786         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
    BudgetCheck
789         If fs.FileExists(path) Then
    stepLabel = currentIdentity & ": PackageRemoveFiles Exists"
    BudgetCheck
792             If nameHolds.Exists(identity & CStr(extension)) Then
793                 privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & identity & CStr(extension)
794                 GoTo KeepHeldFile
            End If
796             On Error Resume Next
797             Err.Clear
    stepLabel = currentIdentity & ": PackageRemoveFiles DeleteFile"
    BudgetCheck
800             fs.DeleteFile path
801             If Err.Number <> 0 Then
802                 If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
803                 PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
804                 Err.Clear
            End If
806             On Error GoTo 0
        End If
KeepHeldFile:
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
817     identity = currentIdentity
818     Set loadedDocs = New Collection
819     Set fs = CreateObject("Scripting.FileSystemObject")
820     template = ResolveTemplate("drawing")
821     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
    BudgetCheck
824     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
825     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
826     Require model, "The drawing model could not be opened"
827     Set packageModelDoc = model
    stepLabel = currentIdentity & ": AttemptPackage Add"
    BudgetCheck
830     loadedDocs.Add model.GetTitle()
831     Set doc = NewFromTemplate(template)
832     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
    BudgetCheck
835     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
    BudgetCheck
838     attemptOldErrors = doc.ShowFeatureErrorDialog
839     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
    BudgetCheck
842     doc.ShowFeatureErrorDialog = False
843     BuildPackage index
844     PackageFinish
845     BlankProperties
846     BuildPackageTitle index
847     native = identity & ".slddrw"
848     pdfFile = identity & ".pdf"
849     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
852     SaveFile fs.BuildPath(folder, native)
853     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
856     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
859     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
860     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
863     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
868     stepLabel = currentIdentity & ": " & kind & " file check"
869     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
    BudgetCheck
872     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
    BudgetCheck
875     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
    BudgetCheck
878     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
882     packagePart = packageFolder & "\" & partFile
883     packageComponents = Empty
884     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
885     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
886     Set packageViews = CreateObject("Scripting.Dictionary")
887     Set packageRecords = CreateObject("Scripting.Dictionary")
888     Set packageDrops = CreateObject("Scripting.Dictionary")
889     Set packageSpaces = CreateObject("Scripting.Dictionary")
890     Set packageTitle = CreateObject("Scripting.Dictionary")
891     packageOrder = ""
892     packageDimCount = 0
893     packageRatioN = 1#
894     packageRatioD = 1#
895     packageSheetW = 0.297
896     packageSheetH = 0.21
897     packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
902     packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
910     Set fs = CreateObject("Scripting.FileSystemObject")
911     On Error Resume Next
    stepLabel = currentIdentity & ": PackageBomTemplate GetExecutablePath"
    BudgetCheck
914     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": PackageBomTemplate GetExtensionName"
    BudgetCheck
917     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": PackageBomTemplate BuildPath"
    BudgetCheck
920     candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    stepLabel = currentIdentity & ": PackageBomTemplate FileExists"
    BudgetCheck
923     found = fs.FileExists(candidate)
924     If Err.Number <> 0 Then
925         found = False
926         Err.Clear
    End If
928     On Error GoTo 0
929     If found Then
930         If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
931             AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
932             found = False
        End If
    End If
935     If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
936     PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
945     Set fs = CreateObject("Scripting.FileSystemObject")
946     Set baseView = packageViews("base")
947     x = fractionX * packageSheetW
948     y = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackagePartsList Name"
    BudgetCheck
951     configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
952     template = PackageBomTemplate()
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
    BudgetCheck
955     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackagePartsList GetName2"
    BudgetCheck
958     callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": PackagePartsList SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
961     If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    stepLabel = currentIdentity & ": PackagePartsList InsertBomTable4"
    BudgetCheck
964     Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
    BudgetCheck
967     doc.ClearSelection2 True
968     Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
969     Set tableAnnotation = bomResult
970     Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
971     PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
977     If Len(text) = 0 Or Len(text) > 9 Then Exit Function
978     For i = 1 To Len(text)
979         If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
981     PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
987     text = Trim$(text)
988     opens = InStr(text, "<")
989     Do While opens > 0
990         closes = InStr(opens, text, ">")
991         If closes = 0 Then Exit Do
992         text = Left$(text, opens - 1) & Mid$(text, closes + 1)
993         opens = InStr(text, "<")
    Loop
995     text = LCase$(Trim$(text))
996     If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
997     PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    stepLabel = currentIdentity & ": PackagePartsListCheck RowCount"
    BudgetCheck
1008     rowCount = CLng(tableAnnotation.RowCount)
    stepLabel = currentIdentity & ": PackagePartsListCheck ColumnCount"
    BudgetCheck
1011     columnCount = CLng(tableAnnotation.ColumnCount)
1012     header = -1
1013     nameColumn = -1
1014     quantityColumn = -1
1015     For r = 0 To rowCount - 1
1016         For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1019             cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
1020             If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
1021                 header = r
1022                 quantityColumn = c
            End If
        Next c
    Next r
1026     If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
1027     For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1030         cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
1031         If Len(headerText) > 0 Then headerText = headerText & " | "
1032         headerText = headerText & cell
1033         If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
1035     If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
1036     count = rowCount - 1
1037     If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
1038     ReDim names(count - 1)
1039     ReDim quantities(count - 1)
1040     ReDim used(count - 1)
1041     i = 0
1042     For r = 0 To rowCount - 1
1043         If r <> header Then
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1046             names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1049             quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
1050             If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
1051             quantities(i) = CLng(quantityText)
1052             If Len(got) > 0 Then got = got & ", "
1053             got = got & names(i) & " " & CStr(quantities(i))
1054             i = i + 1
        End If
    Next r
1057     For k = 0 To UBound(rows)
1058         matched = False
1059         For i = 0 To count - 1
1060             If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
1061                 used(i) = True
1062                 matched = True
1063                 Exit For
            End If
        Next i
1066         If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
1068     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
1075     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
    BudgetCheck
1078     values = sheetObject.GetProperties2()
1079     If Err.Number <> 0 Then
1080         Err.Clear
1081         Exit Function
    End If
1083     On Error GoTo 0
1084     If Not IsArray(values) Then Exit Function
1085     first = LBound(values)
1086     If UBound(values) - first < 6 Then Exit Function
1087     same = False
1088     If UBound(values) - first >= 7 Then same = values(first + 7)
1089     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
1095     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
    BudgetCheck
1098     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
1099     If found = wanted Then Exit Sub
1100     mitigation = "drawing-" & what & "-set"
1101     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
    BudgetCheck
1104     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
    BudgetCheck
1107     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
1108     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
1109     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
1110     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
1115     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
    BudgetCheck
1118     Set sheetObject = drawingInterface.GetCurrentSheet()
1119     Require sheetObject, "The new drawing has no current sheet"
1120     Set packageSheetObject = sheetObject
1121     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
1122     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
1123     properties = PackageSheetProperties(sheetObject)
1124     If paper >= 0 Then
1125         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
1126         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
1127         If CLng(properties(0)) <> paper Then
1128             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
    BudgetCheck
1132             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
1133             properties = PackageSheetProperties(sheetObject)
1134             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
1135             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
1136             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
1139     If Not IsEmpty(properties) Then
1140         packageSheetW = CDbl(properties(5))
1141         packageSheetH = CDbl(properties(6))
    End If
1143     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
    BudgetCheck
1146     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
1147     packageRatioN = numerator
1148     packageRatioD = denominator
1149     properties = PackageSheetProperties(sheetObject)
1150     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
1152         RecordMitigation "drawing-sheet-scale-from-views", True, True
1153         packageScalePending = True
1154         text = "unknown"
    Else
1156         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
1157         text = CStr(CBool(properties(4)))
    End If
1159     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
1165     wanted = packageRatioN / packageRatioD
1166     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1169     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
1171         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
    BudgetCheck
1174         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1177         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1180         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
1181         If ownD = 0 Then
1182             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
1184             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
1187     If packageScalePending Then
1188         packageScalePending = False
1189         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
    BudgetCheck
1197     doc.ClearSelection2 True
1198     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
    BudgetCheck
1201     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
1202     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
    BudgetCheck
1205     doc.ClearSelection2 True
1206     PackageCheckScale created, what, ownN, ownD
1207     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
1212     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
    BudgetCheck
1215     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
    BudgetCheck
1218     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
1221     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
    BudgetCheck
1224     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
1225     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
    BudgetCheck
1228     doc.ClearSelection2 True
1229     PackageCheckScale created, what, 0#, 0#
1230     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
1235     On Error Resume Next
1236     PackageViewAxis = ViewDrop(view)
1237     If Err.Number <> 0 Then
1238         PackageViewAxis = -1
1239         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
1244     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
    BudgetCheck
1250     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
    BudgetCheck
1253     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
1256     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
    BudgetCheck
1259     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
    BudgetCheck
1262     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
    BudgetCheck
1270     matrix = view.ModelToViewTransform.ArrayData
1271     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
1275     If PackageViewAxis(view) <> axisIndex Then Exit Function
1276     If signValue <> 0 Then
1277         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
1279     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
1284     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
1285     found = PackageViewAxis(created)
1286     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
    BudgetCheck
1290     matrix = created.ModelToViewTransform.ArrayData
1291     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
1292     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
1293     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
1294     Set packageViews("base") = created
1295     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
    BudgetCheck
1298     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
1303     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
1304     found = PackageViewAxis(created)
1305     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
1307         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
    BudgetCheck
1310         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
1311         PackageDeleteView created
1312         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
1313         found = PackageViewAxis(created)
1314         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
1315         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
1317     Set packageViews(direction) = created
1318     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
    BudgetCheck
1321     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
1326     If numerator * packageRatioD <> denominator * packageRatioN Then
1327         ownN = numerator
1328         ownD = denominator
    End If
1330     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
    BudgetCheck
1333     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
1334     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
1335     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
    BudgetCheck
1338     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
1344     On Error Resume Next
1345     Set PackageTryPlan = DimensionPlan(records, first, second)
1346     failureNumber = Err.Number
1347     failure = Err.Description
1348     Err.Clear
1349     On Error GoTo 0
1350     If failureNumber <> 0 Then
1351         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
1352         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
    BudgetCheck
1361     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
    BudgetCheck
1364         If plan(k).Exists("rung") Then
1365             PackageRung = plan(k)("rung")
1366             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
1374     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
    BudgetCheck
1377     Set display = view.GetFirstDisplayDimension5()
1378     Do While Not display Is Nothing
1379         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
    BudgetCheck
1382         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
    BudgetCheck
1386     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
1387     failure = Err.Number
1388     Err.Clear
1389     On Error GoTo 0
1390     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
    Dim outlined As Object, onlyOutlines As Collection, record As Object, silhouetteUsed As Boolean
1397     index = packageDimCount
1398     packageDimCount = packageDimCount + 1
1399     If index = 0 Then
1400         ReDim packageValues(0)
    Else
1402         ReDim Preserve packageValues(index)
    End If
1404     packageValues(index) = valueMm
1405     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
1406     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
1407     labels = Split(packageOrder, ",")
1408     For k = 0 To UBound(labels)
1409         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1412         If Not packageRecords.Exists(key) Then
1413             Set activeView = packageViews(key)
1414             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1415             packageDrops(key) = drop
1416             packageSpaces(key) = spaceName
        End If
1418         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
1419         If Not plan Is Nothing Then
1420             chosen = key
1421             Exit For
        End If
    Next k
1424     If Len(chosen) = 0 And IsArray(packageComponents) Then
        ' A seating rim may be obscured by the other component: show hidden edges and ask again, never invent a reference.
1426         For k = 0 To UBound(labels)
1427             key = CStr(labels(k))
1428             Set activeView = packageViews(key)
    stepLabel = currentIdentity & ": PackageDimension SetDisplayMode3"
    BudgetCheck
1431             If activeView.SetDisplayMode3(False, 1, False, False) Then
1432                 Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1433                 packageDrops(key) = drop
1434                 packageSpaces(key) = spaceName
1435                 Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, drop), FlatPoint(second, drop))
1436                 If Not plan Is Nothing Then
1437                     chosen = key
1438                     RecordMitigation "drawing-assembly-hidden-edges", True, True
1439                     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: hidden edges shown for the assembly dimension " & CStr(valueMm)
1440                     Exit For
                End If
            End If
        Next k
    End If
1445     Set outlined = CreateObject("Scripting.Dictionary")
1446     If Len(chosen) = 0 Then
        ' The side outline of a cylinder seen across its axis (the height of a pin) is a silhouette edge, not a model edge, so no edge list holds it. It is accepted
        ' only as ONE straight silhouette edge SolidWorks reports for the view (swViewEntityType_SilhouetteEdge) whose two ends are exactly the dimension's two
        ' points (never as one reference of a pair); the dimension is still read back at its value. A dimension that no edge or silhouette shows stays a miss.
1450         For k = 0 To UBound(labels)
1451             key = CStr(labels(k))
1452             Set activeView = packageViews(key)
1453             Set outlined(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName(), True)
1454             found = 0
1455             For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1458                 If record.Exists("silhouette") Then found = found + 1
            Next record
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1462             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & activeView.GetName2() & ": " & CStr(found) & " silhouette line" & IIf(found = 1, "", "s") & " read (swViewEntityType_SilhouetteEdge)"
1463             If found > 0 Then
1464                 Set onlyOutlines = New Collection
1465                 For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1468                     If record.Exists("silhouette") Then onlyOutlines.Add record
                Next record
1470                 Set plan = PackageTryPlan(onlyOutlines, FlatPoint(first, drop), FlatPoint(second, drop))
1471                 If Not plan Is Nothing Then
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1474                     If plan.Count = 1 Then
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1477                         If plan(1).Exists("silhouette") Then
1478                             chosen = key
1479                             silhouetteUsed = True
1480                             packageSpaces(key) = spaceName
1481                             RecordMitigation "drawing-dimension-silhouette-edge", True, True
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1484                             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the silhouette edge of view " & activeView.GetName2() & " is the reference for the dimension " & CStr(valueMm)
1485                             Exit For
                        End If
                    End If
                End If
            End If
        Next k
    End If
1492     If Len(chosen) = 0 Then
1493         For k = 0 To UBound(labels)
1494             key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1497             If outlined.Exists(key) Then
1498                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), outlined(key), valueMm)
            Else
1500                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), packageRecords(key), valueMm)
            End If
        Next k
    End If
1504     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1505     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
    BudgetCheck
1508     outline = activeView.GetOutline()
1509     rung = PackageRung(plan)
1510     If Len(rung) > 0 Then RecordMitigation rung, True, True
1511     On Error Resume Next
1512     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1513     failureNumber = Err.Number
1514     failure = Err.Description
1515     Err.Clear
1516     On Error GoTo 0
1517     If failureNumber <> 0 Then
1518         found = InStr(1, failure, "measured ", vbTextCompare)
1519         stopAt = 0
1520         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1522         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1523             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1525         Err.Raise failureNumber, , failure
    End If
1527     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1528     If silhouetteUsed Then fallbackSuccesses("drawing-dimension-silhouette-edge") = fallbackSuccesses("drawing-dimension-silhouette-edge") + 1
1529     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1534         For k = 1 To plan.Count
1535             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1539         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1540         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1544     For k = 0 To plan.Count - 1
1545         If k > 0 Then text = text & " + "
1546         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1550     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1557     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1558     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1559     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1560     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1561     For a = 0 To 1
1562         For b = 0 To 1
1563             For c = 0 To 1
1564                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1565                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1569     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1575     first = LBound(matrix)
1576     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1577     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1578     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
1590     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
    BudgetCheck
1593     matrix = source.ModelToViewTransform.ArrayData
1594     For i = 0 To 2
1595         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
    BudgetCheck
1599     outline = source.GetOutline()
1600     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1601     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1602     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1603     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1604     If PackageBoxFits(matrix, outline) Then
1605         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1609         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
    BudgetCheck
1612         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1613         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1614         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1615         matrix = fitted
1616         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1618     For side = 0 To 1
1619         For i = 0 To 2
1620             point(i) = middle(i)
        Next i
1622         point(cutAxis) = coordinate * 0.001
1623         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1624         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1626     If vertical Then
1627         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1628         firstX = endPoint(0)(0)
1629         secondX = endPoint(0)(0)
1630         firstY = bottomEdge - SECTION_MARGIN
1631         secondY = topEdge + SECTION_MARGIN
    Else
1633         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1634         firstX = leftEdge - SECTION_MARGIN
1635         secondX = rightEdge + SECTION_MARGIN
1636         firstY = endPoint(0)(1)
1637         secondY = endPoint(0)(1)
    End If
1639     placeX = fractionX * packageSheetW
1640     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1643     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
    BudgetCheck
1646     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1649     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
    BudgetCheck
1652     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1653     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1655     readText = ""
1656     On Error Resume Next
1657     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
    BudgetCheck
1660     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
    BudgetCheck
1663     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
    BudgetCheck
1666     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1667     If Err.Number <> 0 Then
1668         readText = ""
1669         Err.Clear
    End If
1671     On Error GoTo 0
1672     If Len(readText) = 0 Then
1673         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1675         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
    BudgetCheck
1679     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1681         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1684         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
1687         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
    BudgetCheck
1690         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1691         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
    BudgetCheck
1695     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1696     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1699     doc.ClearSelection2 True
1700     PackageCheckScale created, "section", 0#, 0#
1701     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1704     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
    BudgetCheck
1707     Set sectionData = created.GetSection()
1708     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
    BudgetCheck
1711     labelText = CStr(sectionData.GetLabel())
1712     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1713     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1716     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1722     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1723     If Len(listing) = 0 Then listing = "no dimensions"
1724     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1730     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
    BudgetCheck
1733     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
    BudgetCheck
1736     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
    BudgetCheck
1739     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1740         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1742     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1748     shown = False
1749     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
    BudgetCheck
1752     Set titleBlock = packageSheetObject.TitleBlock
1753     If Err.Number <> 0 Then
1754         Err.Clear
1755         Set titleBlock = Nothing
    End If
1757     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
    BudgetCheck
1760         notes = titleBlock.GetNotes()
1761         If Err.Number <> 0 Then
1762             Err.Clear
1763             notes = Empty
        End If
    End If
1766     On Error GoTo 0
1767     If Not titleBlock Is Nothing Then
1768         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
    BudgetCheck
1771         For Each key In packageTitle.Keys
1772             found = False
1773             If IsArray(notes) Then
1774                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
    BudgetCheck
1777                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1780             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
    BudgetCheck
1785     For Each key In packageTitle.Keys
1786         If Len(names) > 0 Then names = names & ", "
1787         names = names & CStr(key)
    Next key
1789     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1791         RecordMitigation "title-block-property-only", True, True
1792         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1793         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1795         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1800     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1804     Select Case index
        Case 0: PackageId = "D10a"
        Case 1: PackageId = "D11a"
        Case 2: PackageId = "D12a"
        Case 3: PackageId = "D13a"
        Case 4: PackageId = "D14a"
        Case 5: PackageId = "D15a"
        Case 6: PackageId = "D16a"
        Case 7: PackageId = "D17a"
        Case 8: PackageId = "D18a"
        Case 9: PackageId = "D19a"
    End Select
End Function

Private Function PackageModel(ByVal index As Long) As String
1819     Select Case index
        Case 0: PackageModel = "F04a"
        Case 1: PackageModel = "D04a"
        Case 2: PackageModel = "D06a"
        Case 3: PackageModel = "P03a"
        Case 4: PackageModel = "P03b"
        Case 5: PackageModel = "P07a"
        Case 6: PackageModel = "P08a"
        Case 7: PackageModel = "P06a"
        Case 8: PackageModel = "P06b"
        Case 9: PackageModel = "F10a"
    End Select
End Function

Private Function PackageExtension(ByVal index As Long) As String
    ' the model's file extension: .sldasm for an assembly (a parts list is read back from its components), else .sldprt
1835     PackageExtension = ".sldprt"
1836     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1842     PackageDocType = swDocPART
1843     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1848     Select Case index
        Case 0: PackageState = 0
        Case 1: PackageState = 0
        Case 2: PackageState = 0
        Case 3: PackageState = 0
        Case 4: PackageState = 0
        Case 5: PackageState = 0
        Case 6: PackageState = 0
        Case 7: PackageState = 0
        Case 8: PackageState = 0
        Case 9: PackageState = 0
    End Select
End Function

Private Function PackageReason(ByVal index As Long) As String
1863     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1868     Select Case index
        Case 0: BuildPackage0
        Case 1: BuildPackage1
        Case 2: BuildPackage2
        Case 3: BuildPackage3
        Case 4: BuildPackage4
        Case 5: BuildPackage5
        Case 6: BuildPackage6
        Case 7: BuildPackage7
        Case 8: BuildPackage8
        Case 9: BuildPackage9
    End Select
End Sub

Private Sub BuildPackageTitle(ByVal index As Long)
1883     Select Case index
        Case 0: BuildPackageTitle0
        Case 1: BuildPackageTitle1
        Case 2: BuildPackageTitle2
        Case 3: BuildPackageTitle3
        Case 4: BuildPackageTitle4
        Case 5: BuildPackageTitle5
        Case 6: BuildPackageTitle6
        Case 7: BuildPackageTitle7
        Case 8: BuildPackageTitle8
        Case 9: BuildPackageTitle9
    End Select
End Sub

Private Sub BuildPackage0()
1898     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1899     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1900     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1901     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1902     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1903     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1904     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1905     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1906     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1907     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1908     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1909     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1913     PackageProperty "Title", "F04a drawing"
1914     PackageProperty "DrawnBy", "Fixture Builder"
1915     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1919     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1920     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1921     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1922     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1923     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1924     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1925     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1926     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1927     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1928     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1929     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1933     PackageProperty "Title", "D04a drawing"
1934     PackageProperty "DrawnBy", "Fixture Builder"
1935     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1939     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1940     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1941     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1942     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1943     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1944     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1945     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1946     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1947     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1948     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1949     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1950     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1954     PackageProperty "Title", "D06a drawing"
1955     PackageProperty "DrawnBy", "Fixture Builder"
1956     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1960     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1961     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1962     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1963     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1964     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1965     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1966     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1967     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1968     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1969     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1970     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1971     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1975     PackageProperty "Title", "P03a drawing"
1976     PackageProperty "DrawnBy", "Fixture Builder"
1977     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1981     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1982     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1983     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1984     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1985     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1986     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1987     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1988     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1989     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1990     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1991     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1992     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1996     PackageProperty "Title", "P03b drawing"
1997     PackageProperty "DrawnBy", "Fixture Builder"
1998     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
2002     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
2003     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2004     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2005     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2006     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2007     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2008     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
2009     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
2010     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
2011     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
2012     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
2013     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
2014     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
2018     PackageProperty "Title", "P07a drawing"
2019     PackageProperty "DrawnBy", "Fixture Builder"
2020     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
2024     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
2025     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2026     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2027     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2028     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2029     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2030     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
2031     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
2032     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
2033     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
2034     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
2038     PackageProperty "Title", "P08a drawing"
2039     PackageProperty "DrawnBy", "Fixture Builder"
2040     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
2044     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
2045     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2046     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2047     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2048     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2049     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2050     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2051     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2052     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2053     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
2054     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
2055     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
2059     PackageProperty "Title", "P06a drawing"
2060     PackageProperty "DrawnBy", "Fixture Builder"
2061     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
2065     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
2066     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2067     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2068     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2069     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2070     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2071     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2072     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2073     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2074     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
2075     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
2076     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
2080     PackageProperty "Title", "P06b drawing"
2081     PackageProperty "DrawnBy", "Fixture Builder"
2082     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
2086     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
2087     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
2088     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2089     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2090     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2091     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2092     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2093     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
2094     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
2095     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2096     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
2097     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
2098     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
2102     PackageProperty "Title", "F10a drawing"
2103     PackageProperty "DrawnBy", "Fixture Builder"
2104     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
    ' Only FIXTURE_UNATTENDED=1 (a queued run). SESSIONNAME is empty inside SolidWorks' VBA on a normal desktop (2026.11.29.1 field run),
    ' so it must never decide this; the name box has its own 120 s timeout to Cancel.
2110     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
    BudgetCheck
2117     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
    BudgetCheck
2120     parent = fs.GetParentFolderName(path)
2121     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
    BudgetCheck
2124     fs.CreateFolder path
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
2138     On Error Resume Next
2139     If variable = "MYDOCUMENTS" Then
2140         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
2142         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
2143         If value = "%" & variable & "%" Then value = ""
    End If
2145     If Err.Number <> 0 Then value = ""
2146     Err.Clear
2147     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
2152     pub = Replace(EnvText("PUBLIC"), "/", "\")
2153     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
2154         pub = Left$(pub, Len(pub) - 1)
    Loop
2156     If Len(pub) = 0 Then
2157         result = "C:\FixtureBuilder"
    Else
2159         result = pub & "\Documents\FixtureBuilder"
    End If
2161     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
2165     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
2173     inside = (Len(user) >= 3)
2174     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
2175     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
2179     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
2185     If Len(needle) > 0 Then
2186         pos = InStr(1, text, needle, vbBinaryCompare)
2187         Do While pos > 0 And Not found
2188             before = ""
2189             after = ""
2190             If pos > 1 Then before = Mid$(text, pos - 1, 1)
2191             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
2192             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
2193             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
2196     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
2201     If Len(needle) > 0 Then hit = (part = needle)
2202     If Len(needle) > 0 And Not hit Then
2203         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
2205     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
2210     p = LCase$(Replace(Trim$(path), "/", "\"))
2211     Do While Len(p) > 0 And Right$(p, 1) = "\"
2212         p = Left$(p, Len(p) - 1)
    Loop
2214     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
2218     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
2223     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
2224     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
2228     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
2235     t = Trim$(path)
2236     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
2246     p = NormalPath(path)
2247     profile = NormalPath(EnvText("USERPROFILE"))
2248     names(0) = LCase$(EnvText("USERNAME"))
2249     names(1) = LeafOf(profile)
2250     machines(0) = LCase$(EnvText("COMPUTERNAME"))
2251     machines(1) = LCase$(EnvText("USERDOMAIN"))
2252     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
2253     roots(0) = NormalPath(EnvText("OneDrive"))
2254     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
2255     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
2256     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
2257     parts = Split(p, "\")
2258     If identity Then
2259         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
2261     If Len(why) = 0 And identity Then
2262         For k = 0 To 3
2263             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
2266     If Len(why) = 0 And identity Then
2267         For k = 0 To 1
2268             If Len(names(k)) > 0 Then
2269                 For i = 0 To UBound(parts)
2270                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
2275     If Len(why) = 0 And identity Then
2276         For k = 0 To 2
2277             For i = 0 To UBound(parts)
2278                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
2282     If Len(why) = 0 And identity Then
2283         For i = 0 To UBound(parts)
2284             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
2287     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
2288     If Len(why) = 0 Then
2289         For i = 0 To UBound(parts) - 1
2290             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
2295     If Len(why) = 0 Then
2296         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
2298     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
2303     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
2304     If Len(why) = 0 Then
2305         PersonalPathReason = ""
    Else
2307         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
2313     why = PersonalWhy(path, True)
2314     If Len(why) = 0 Then
2315         PersonalTemplateReason = ""
    Else
2317         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
2325     For i = 1 To Len(text)
2326         ch = Mid$(text, i, 1)
2327         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
2328         result = result & ch
    Next i
2330     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
2335     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
2341     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
2347     result = text
2348     If Len(needle) > 0 Then
2349         If NameInsideComponents(LCase$(needle)) Then
2350             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
2351             result = regex.Replace(result, "$1" & marker)
        Else
2353             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
2354             result = regex.Replace(result, "$1" & marker)
        End If
    End If
2357     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
2368     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
2369     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
2370     result = text
2371     Set regex = CreateObject("VBScript.RegExp")
2372     regex.Global = True
2373     regex.IgnoreCase = True
2374     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2375     result = regex.Replace(result, "$1<user>$2<path>")
2376     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
2377     result = regex.Replace(result, "$1<user>")
2378     roots(0) = EnvText("USERPROFILE")
2379     roots(1) = EnvText("OneDrive")
2380     roots(2) = EnvText("OneDriveCommercial")
2381     roots(3) = EnvText("MYDOCUMENTS")
2382     roots(4) = EnvText("OneDriveConsumer")
2383     For k = 0 To 4
2384         If Len(roots(k)) > 0 Then
2385             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2386             result = regex.Replace(result, "<user>$1<path>")
2387             regex.Pattern = RootPattern(roots(k))
2388             result = regex.Replace(result, "<user>")
        End If
    Next k
2391     names(0) = EnvText("USERNAME")
2392     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2394     If Len(names(1)) > Len(names(0)) Then
2395         swap = names(0)
2396         names(0) = names(1)
2397         names(1) = swap
    End If
2399     machines(0) = EnvText("COMPUTERNAME")
2400     machines(1) = EnvText("USERDOMAIN")
2401     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2402     For k = 0 To 1
2403         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2405     For k = 0 To 2
2406         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2408     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2409     result = regex.Replace(result, "$1<share>")
2410     PrivacyScrub = result
End Function

Private Function BoxText(ByVal text As String, ByVal keepPath As String) As String
    ' The text of a finish box: everything goes through PrivacyScrub except the one path to the file to attach, which is shown whole because only
    ' this computer sees the box (the Desktop path carries the user name). Logs never use this: they get PrivacyScrub's text.
    Dim p As Long
2417     If Len(keepPath) > 0 Then p = InStr(1, text, keepPath, vbBinaryCompare)
2418     If p = 0 Then
2419         BoxText = PrivacyScrub(text)
    Else
2421         BoxText = PrivacyScrub(Left$(text, p - 1)) & keepPath & PrivacyScrub(Mid$(text, p + Len(keepPath)))
    End If
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2427     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function PlaceOnDesktop(ByVal folder As String) As String
    ' The file the person must send. Called only for a zip that MakeZip made (the sweep, the personal-run rules and the -private handling all
    ' passed): that zip is copied to the Desktop, and the copy is the file; if the Desktop is missing or the copy fails, the zip stays where it is and
    ' is the file. The log says "copied to the Desktop" (no path) or why not. Nothing but the zip is ever copied.
    Dim copied As String, why As String
2435     PlaceOnDesktop = folder & ".zip"
2436     If Not COPY_ZIP_TO_DESKTOP Then
2437         AppendLog folder, "setup", "desktop", 0, 0, "Desktop copy: off by setting; the zip stays in the output folder"
2438         Exit Function
    End If
2440     If CopyToDesktop(folder & ".zip", copied, why) Then
2441         PlaceOnDesktop = copied
2442         AppendLog folder, "setup", "desktop", 0, 0, "copied to the Desktop"
    Else
2444         AppendLog folder, "setup", "desktop", 0, 0, "Desktop copy: not made (" & why & "); the zip stays in the output folder"
    End If
End Function

Private Function CopyToDesktop(ByVal zipPath As String, ByRef copied As String, ByRef why As String) As Boolean
    ' Copies the one checked zip to the Desktop as Windows resolves it (DesktopFolder). Never raises; why is "" or the reason, without a path.
    Dim fs As Object, desktop As String, target As String
2451     On Error GoTo Failed
2452     copied = ""
2453     why = ""
2454     If sweepListFailed Or Len(privateStuck) > 0 Or LCase$(Right$(zipPath, 4)) <> ".zip" Then
2455         why = "no checked zip to copy"
2456         Exit Function
    End If
2458     If Not ZipReady(zipPath) Then
2459         why = "no checked zip to copy"
2460         Exit Function
    End If
2462     desktop = DesktopFolder(why)
2463     If Len(desktop) = 0 Then
2464         why = "Windows names no Desktop folder"
2465         Exit Function
    End If
2467     Set fs = CreateObject("Scripting.FileSystemObject")
2468     If Not fs.FolderExists(desktop) Then
2469         why = "the Desktop folder is missing"
2470         Exit Function
    End If
2472     target = fs.BuildPath(desktop, fs.GetFileName(zipPath))
2473     fs.CopyFile zipPath, target, True
2474     If fs.FileExists(target) Then
2475         If fs.GetFile(target).Size = fs.GetFile(zipPath).Size Then
2476             copied = target
2477             CopyToDesktop = True
2478             Exit Function
        End If
    End If
2481     why = "the copy is not the same size"
2482     GoTo Partial
Failed:
2484     why = "error " & CStr(Err.Number) & ": " & PrivacyScrub(Err.Description)
2485     Err.Clear
Partial:
2487     On Error Resume Next
2488     If Len(target) > 0 Then
2489         If fs.FileExists(target) Then fs.DeleteFile target, True
    End If
2491     Err.Clear
End Function

Private Function DesktopFolder(ByRef why As String) As String
    ' The Desktop as Windows resolves it: WScript.Shell SpecialFolders("Desktop"), then Shell.Application's Desktop namespace when that is empty. Never a
    ' typed or USERPROFILE-built path. "" when neither answers.
    Dim found As String
2498     On Error Resume Next
2499     found = CStr(CreateObject("WScript.Shell").SpecialFolders("Desktop"))
2500     If Err.Number <> 0 Then
2501         found = ""
2502         Err.Clear
    End If
2504     If Len(Trim$(found)) = 0 Then
2505         found = CStr(CreateObject("Shell.Application").Namespace(0).Self.Path)
2506         If Err.Number <> 0 Then
2507             found = ""
2508             Err.Clear
        End If
    End If
2511     DesktopFolder = Trim$(found)
2512     Err.Clear
End Function

Private Function FinishLogText(ByVal text As String, ByVal attachPath As String, ByVal zipPath As String) As String
    ' The finish text for the log: the Desktop path is never written; <Desktop>\<zip name> stands in for it.
2517     FinishLogText = text
2518     If Len(attachPath) > 0 And attachPath <> zipPath Then FinishLogText = Replace(text, attachPath, "<Desktop>\" & CreateObject("Scripting.FileSystemObject").GetFileName(zipPath))
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2524     On Error Resume Next
2525     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
    BudgetCheck
2528     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
    BudgetCheck
2531     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2532     If Err.Number <> 0 Then ZipReady = False
2533     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the zip error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2539     On Error Resume Next
2540     Set fs = CreateObject("Scripting.FileSystemObject")
2541     If fs.FileExists(errorFile) Then
2542         Set stream = fs.OpenTextFile(errorFile, 1)
2543         text = stream.ReadAll
2544         stream.Close
    End If
2546     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2547     If Len(text) > 300 Then text = Left$(text, 300)
2548     If Len(text) = 0 Then text = "no error text"
2549     ZipErrorHead = PrivacyScrub(text)
2550     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2556     On Error Resume Next
2557     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
    BudgetCheck
2560     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
    BudgetCheck
2563     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2564     Err.Clear
End Sub

Private Sub ScanTempRemove(ByVal tempDir As String)
    ' The per-run scan folder under the Windows temp folder holds only files the scan wrote: remove them, then the empty folder.
    ' Never a recursive folder delete; an error here is left to the caller's Err check.
    Dim fs As Object
2571     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempRemove FolderExists"
    BudgetCheck
2574     If Not fs.FolderExists(tempDir) Then Exit Sub
    stepLabel = currentIdentity & ": ScanTempRemove GetFolder"
    BudgetCheck
2577     If fs.GetFolder(tempDir).Files.Count > 0 Then fs.DeleteFile fs.BuildPath(tempDir, "*"), True
2578     RmDir tempDir
End Sub

Private Function ScanTempInFolder(ByVal folder As String) As Boolean
    Dim fs As Object, item As Object
2583     On Error GoTo Failed
2584     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
    BudgetCheck
2587     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
    BudgetCheck
2590         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    Next item
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
    BudgetCheck
2594     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
    BudgetCheck
2597         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    stepLabel = currentIdentity & ": ScanTempInFolder Path"
    BudgetCheck
2600         If ScanTempInFolder(item.Path) Then ScanTempInFolder = True: Exit Function
    Next item
2602     Exit Function
Failed:
2604     ScanTempInFolder = True
End Function

Private Function ZipInMacro(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' The zip, written by the macro itself (2026.12.02.1: no PowerShell anywhere): stored entries with CRC-32, the folder's own name as the top folder, as
    ' the earlier zip step made it. A failure is written to errorFile (ASCII, scrubbed). True only if WriteZip finished, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim fs As Object, channel As Integer, wrote As Boolean
2612     ZipRemoveOld folder
2613     Set fs = CreateObject("Scripting.FileSystemObject")
2614     On Error GoTo Failed
2615     wrote = WriteZip(folder, folder & ".zip")
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2618     ZipInMacro = wrote And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
2619     Exit Function
Failed:
2621     On Error Resume Next
2622     Close
2623     channel = FreeFile
2624     Open errorFile For Output As #channel
2625     Print #channel, PrivacyScrub(Err.Description)
2626     Close #channel
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2629     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
2630     ZipInMacro = False
End Function

Private Sub ZipCollect(ByVal fs As Object, ByVal folder As String, ByVal prefix As String, ByRef names As Collection, ByRef paths As Collection)
    ' Every file under folder, in the order the folder lists them, with its name inside the zip (prefix + "/" + the path below the folder).
    Dim item As Object
    stepLabel = currentIdentity & ": ZipCollect GetFolder"
    BudgetCheck
2638     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ZipCollect Add"
    BudgetCheck
2641         names.Add prefix & "/" & item.Name
    stepLabel = currentIdentity & ": ZipCollect Add"
    BudgetCheck
2644         paths.Add item.Path
    Next item
    stepLabel = currentIdentity & ": ZipCollect GetFolder"
    BudgetCheck
2648     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ZipCollect Path"
    BudgetCheck
2651         ZipCollect fs, item.Path, prefix & "/" & item.Name, names, paths
    Next item
End Sub

' Zip signatures in decimal: 67324752 = PK\3\4 local header, 33639248 = PK\1\2 central entry, 101010256 = PK\5\6 end record.
' CRC-32 polynomial -306674912 = EDB88320 hex. Entries are stored (method 0), version 20, no flags.
Private Function WriteZip(ByVal folder As String, ByVal targetZip As String) As Boolean
    Dim fs As Object, names As Collection, paths As Collection, zf As Integer, src As Integer, data() As Byte, nameBytes() As Byte
    Dim entryNames() As String, crcs() As Long, sizes() As Long, offsets() As Long, times() As Integer, dates() As Integer
    Dim n As Long, i As Long, size As Long, crc As Long, cdStart As Long, cdSize As Long, stamp As Date, leaf As String
2661     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": WriteZip GetFileName"
    BudgetCheck
2664     leaf = fs.GetFileName(folder)
2665     Set names = New Collection
2666     Set paths = New Collection
2667     ZipCollect fs, folder, leaf, names, paths
    stepLabel = currentIdentity & ": WriteZip Count"
    BudgetCheck
2670     n = names.Count
2671     If n = 0 Then Exit Function
    stepLabel = currentIdentity & ": WriteZip FileExists"
    BudgetCheck
2674     If fs.FileExists(targetZip) Then fs.DeleteFile targetZip, True
2675     ReDim entryNames(0 To n - 1): ReDim crcs(0 To n - 1): ReDim sizes(0 To n - 1): ReDim offsets(0 To n - 1)
2676     ReDim times(0 To n - 1): ReDim dates(0 To n - 1)
2677     zf = FreeFile
2678     Open targetZip For Binary Access Write As #zf
2679     For i = 0 To n - 1
2680         entryNames(i) = CStr(names(i + 1))
    stepLabel = currentIdentity & ": WriteZip GetFile"
    BudgetCheck
2683         size = fs.GetFile(CStr(paths(i + 1))).Size
2684         If size > 0 Then
2685             ReDim data(0 To size - 1)
2686             src = FreeFile
2687             Open CStr(paths(i + 1)) For Binary Access Read As #src
2688             Get #src, 1, data
2689             Close #src
        End If
2691         crc = Crc32(data, size)
    stepLabel = currentIdentity & ": WriteZip GetFile"
    BudgetCheck
2694         stamp = fs.GetFile(CStr(paths(i + 1))).DateLastModified
2695         times(i) = DosTime(stamp)
2696         dates(i) = DosDate(stamp)
2697         crcs(i) = crc
2698         sizes(i) = size
2699         offsets(i) = Seek(zf) - 1
2700         nameBytes = ZipNameBytes(entryNames(i))
2701         PutL zf, 67324752
2702         PutI zf, 20: PutI zf, 0: PutI zf, 0
2703         PutI zf, times(i): PutI zf, dates(i)
2704         PutL zf, crc: PutL zf, size: PutL zf, size
2705         PutI zf, UBound(nameBytes) + 1: PutI zf, 0
2706         Put #zf, , nameBytes
2707         If size > 0 Then Put #zf, , data
2708         Erase data
    Next i
2710     cdStart = Seek(zf) - 1
2711     For i = 0 To n - 1
2712         nameBytes = ZipNameBytes(entryNames(i))
2713         PutL zf, 33639248
2714         PutI zf, 20: PutI zf, 20: PutI zf, 0: PutI zf, 0
2715         PutI zf, times(i): PutI zf, dates(i)
2716         PutL zf, crcs(i): PutL zf, sizes(i): PutL zf, sizes(i)
2717         PutI zf, UBound(nameBytes) + 1: PutI zf, 0: PutI zf, 0
2718         PutI zf, 0: PutI zf, 0: PutL zf, 0
2719         PutL zf, offsets(i)
2720         Put #zf, , nameBytes
    Next i
2722     cdSize = Seek(zf) - 1 - cdStart
2723     PutL zf, 101010256
2724     PutI zf, 0: PutI zf, 0: PutI zf, n: PutI zf, n
2725     PutL zf, cdSize: PutL zf, cdStart: PutI zf, 0
2726     Close #zf
    stepLabel = currentIdentity & ": WriteZip FileExists"
    BudgetCheck
2729     WriteZip = fs.FileExists(targetZip)
End Function

Private Function ZipNameBytes(ByVal text As String) As Variant
    ' The entry name as ASCII bytes (the names are our own: recipe ids, results.json, the log); anything else becomes a question mark.
    ' Returned As Variant (a Byte array inside): LibreOffice Basic, the CI compile gate, refuses an array return type.
    Dim bytes() As Byte, i As Long, code As Long
2736     ReDim bytes(0 To Len(text) - 1)
2737     For i = 1 To Len(text)
2738         code = AscW(Mid$(text, i, 1))
2739         If code < 32 Or code > 126 Then code = 63
2740         bytes(i - 1) = CByte(code)
    Next i
2742     ZipNameBytes = bytes
End Function

Private Sub PutL(ByVal channel As Integer, ByVal value As Long)
2746     Put #channel, , value
End Sub

Private Sub PutI(ByVal channel As Integer, ByVal value As Long)
    Dim v As Integer
2751     If value > 32767 Then value = value - 65536
2752     v = CInt(value)
2753     Put #channel, , v
End Sub

Private Function Crc32(ByRef data() As Byte, ByVal size As Long) As Long
2757     Static table(0 To 255) As Long, ready As Boolean
    Dim i As Long, j As Long, c As Long
2759     If Not ready Then
2760         For i = 0 To 255
2761             c = i
2762             For j = 0 To 7
2763                 If (c And 1) <> 0 Then
2764                     c = (((c And -2) \ 2) And 2147483647) Xor -306674912
                Else
2766                     c = ((c And -2) \ 2) And 2147483647
                End If
            Next j
2769             table(i) = c
        Next i
2771         ready = True
    End If
2773     c = -1
2774     For i = 0 To size - 1
2775         c = table((c Xor data(i)) And 255) Xor (((c And -256) \ 256) And 16777215)
    Next i
2777     Crc32 = Not c
End Function

Private Function DosTime(ByVal d As Date) As Integer
    Dim v As Long
2782     v = Hour(d) * 2048& + Minute(d) * 32& + Second(d) \ 2
2783     If v > 32767 Then v = v - 65536
2784     DosTime = CInt(v)
End Function

Private Function DosDate(ByVal d As Date) As Integer
    Dim v As Long
2789     v = (Year(d) - 1980) * 512& + Month(d) * 32& + Day(d)
2790     If v > 32767 Then v = v - 65536
2791     DosDate = CInt(v)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2799     On Error GoTo Failed
2800     zipPath = folder & ".zip"
2801     Set fs = CreateObject("Scripting.FileSystemObject")
2802     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
    BudgetCheck
2805     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
    BudgetCheck
2808     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
    BudgetCheck
2811     stream.Close
2812     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2815     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2818     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2821     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
    BudgetCheck
2824     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2825     started = Now
2826     lastSize = -1
2827     Do While DateDiff("s", started, Now) < 120
2828         pause = Timer + 0.25
2829         Do While Timer >= pause - 0.25 And Timer < pause
2830             DoEvents
        Loop
2832         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
    BudgetCheck
2835         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
    BudgetCheck
2838         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
    BudgetCheck
2841             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2842             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
    BudgetCheck
2845                 If innerSpace.Items.Count >= wanted And size > 22 Then
2846                     If size = lastSize Then steady = steady + 1 Else steady = 0
2847                     If steady >= 8 Then
2848                         complete = True
2849                         Exit Do
                    End If
                End If
            End If
        End If
2854         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2857     ZipWithShell = complete And ZipReady(zipPath)
2858     Exit Function
Failed:
2860     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2866     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
    BudgetCheck
2869         If mitigations.Exists(CStr(itemName)) Then
2870             If Len(text) > 0 Then text = text & " "
2871             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2874     ZipMitigationLine = "mitigations: " & text
End Function

Private Function PrivateRunExtra(ByVal folder As String) As String
    ' "" when the folder holds exactly the files a personal run may zip (results.json, FixtureDrawings.log) and no subfolder; else the other names
    ' (names only), or "a folder that could not be listed".
    Dim fs As Object, item As Object, names As String, leaf As String
2881     On Error GoTo unreadable
2882     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
    BudgetCheck
2885     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2888         leaf = LCase$(CStr(item.Name))
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2891         If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name)
    Next item
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
    BudgetCheck
2895     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2898         names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name) & " (a folder)"
    Next item
2900     PrivateRunExtra = names
2901     Exit Function
unreadable:
2903     PrivateRunExtra = "a folder that could not be listed"
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. The zip is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second try with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String, extra As String
2912     zipPath = folder & ".zip"
2913     errorFile = folder & "-zip-error.txt"
2914     On Error Resume Next
2915     ZipRemoveOld folder
    ' A personal run (the drawings package, after OK): every drawing is private and was moved out, so the folder must hold exactly results.json and
    ' FixtureDrawings.log. Checked before every zip route (the in-macro zip and the Shell.Application fallback zip the whole folder):
    ' anything else there, or a folder that cannot be listed, means no zip.
2919     If ScanTempInFolder(folder) Then
2920         AppendLog folder, "setup", "zip", 0, 0, "zip refused: scan temp in output folder"
2921         Exit Function
    End If
2923     If Len(privateStuck) > 0 Then Exit Function
2924     If privateRun And Not namesAllowed Then
2925         extra = PrivateRunExtra(folder)
2926         If Len(extra) > 0 Then
2927             AppendLog folder, "setup", "zip", 0, 0, "zip: not made: on a personal run the folder may hold only results.json and FixtureDrawings.log; it also holds " & extra
2928             privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & extra
2929             MakeZip = False
2930             Exit Function
        End If
    End If
2933     If ZipInMacro(folder, errorFile) Then MakeZip = True: Exit Function
2934     Err.Clear
2935     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
2936     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
    BudgetCheck
2939     app.CloseAllDocuments True
2940     Err.Clear
2941     If ZipInMacro(folder, errorFile) Then
2942         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
2943         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second try wrote the zip"
2944         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
2945         MakeZip = True: Exit Function
    End If
2947     Err.Clear
2948     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
2949     RecordMitigation "zip-shell-application", True, True
2950     If ZipWithShell(folder) Then
2951         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
2952         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
2953         MakeZip = True
    Else
2955         Err.Clear
2956         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
2958     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function BudgetElapsed() As Double
    ' Seconds since the recipe started, midnight-safe (Timer restarts at midnight).
    Dim seconds As Double
2964     seconds = Timer - budgetStart
2965     If seconds < 0 Then seconds = seconds + 86400#
2966     BudgetElapsed = seconds
End Function

Private Sub BudgetCheck()
    ' Called after every step label is set: a recipe that has run over BUDGET_SECONDS is stopped here. The message is kept, so the next step of the same
    ' recipe stops again if a retry ladder (On Error Resume Next) swallowed this one; no further candidates or retries get anywhere.
2972     If Not budgetOn Then Exit Sub
2973     If BudgetElapsed() <= BUDGET_SECONDS Then Exit Sub
2974     If Len(budgetTripped) = 0 Then budgetTripped = "time budget: over " & CStr(BUDGET_SECONDS) & " s at " & stepLabel
2975     Err.Raise vbObjectError + 513, , budgetTripped
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
2980     needle = """status"":" & Quote(status) & ",""error"""
2981     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
2987     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
2988     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
2993     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
2996     TryTopologySelect = topology.Select4(appendSelection, data)
2997     Exit Function
Failed:
2999     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
3004     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
3005     mitigations(itemName) = mitigations(itemName) + 1
3006     If primaryFailed Then
3007         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
3008         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
3009         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
3015     For Each itemName In mitigations.Keys
3016         If Len(entries) > 0 Then entries = entries & " "
3017         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
3018         If primaryFailures.Exists(itemName) Then
3019             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
3022     If Len(entries) = 0 Then entries = "none"
3023     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
3028     For Each itemName In mitigations.Keys
3029         If Len(entries) > 0 Then entries = entries & ","
3030         counts = "{""count"":" & CStr(mitigations(itemName))
3031         If primaryFailures.Exists(itemName) Then
3032             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
3034         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
3036     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
3041     Set fs = CreateObject("Scripting.FileSystemObject")
3042     If Len(tried) > 0 Then tried = tried & "; "
3043     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
    BudgetCheck
3046     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    ' The template for a kind, once per run (2026.12.02.1): a file path, or a stand-in that NewFromTemplate understands (<NewPart>, <NewAssembly>,
    ' <Empty>, <EmptyDrawing>). A kind with no template at all is cached too, so it is looked for once and says the same thing each time.
    Dim found As String
3053     If templateCache Is Nothing Then Set templateCache = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": ResolveTemplate Exists"
    BudgetCheck
3056     If templateCache.Exists(kind) Then
3057         found = CStr(templateCache(kind))
3058         If Left$(found, 1) = "!" Then Err.Raise 5, , Mid$(found, 2)
3059         ResolveTemplate = found
3060         Exit Function
    End If
3062     On Error GoTo Missing
3063     found = FindTemplate(kind)
3064     On Error GoTo 0
3065     templateCache(kind) = found
3066     ResolveTemplate = found
3067     Exit Function
Missing:
3069     templateCache(kind) = "!" & Err.Description
3070     Err.Raise 5, , Err.Description
End Function

Private Sub TemplateSay(ByVal text As String)
    ' What the template search did, for the log: written at once when the run folder exists, else kept until it does.
3075     If Len(templateLogFolder) > 0 Then
3076         AppendLog templateLogFolder, "setup", "template", 0, 0, text
    Else
3078         templateNotes = templateNotes & text & vbLf
    End If
End Sub

Private Sub TemplateFlush(ByVal folder As String)
    Dim noteText As Variant
3084     templateLogFolder = folder
3085     For Each noteText In Split(templateNotes, vbLf)
3086         If Len(CStr(noteText)) > 0 Then AppendLog folder, "setup", "template", 0, 0, CStr(noteText)
    Next noteText
3088     templateNotes = ""
End Sub

Private Function FindTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String, mode As Long
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String, roots As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
    Dim budget As Long, hit As String, firstAny As String
3096     Set fs = CreateObject("Scripting.FileSystemObject")
3097     Select Case kind
        Case "part"
3099             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot": mode = 1
        Case "assembly"
3101             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot": mode = 2
        Case "drawing"
3103             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot": mode = 3
    End Select
    stepLabel = currentIdentity & ": FindTemplate GetExtensionName"
    BudgetCheck
3107     extension = fs.GetExtensionName(filename)
3108     If Len(override) > 0 Then
3109         candidate = TryTemplate(override, tried)
3110         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3113             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (the override in the macro)"
3114             FindTemplate = candidate
3115             Exit Function
        End If
    End If
    stepLabel = currentIdentity & ": FindTemplate GetUserPreferenceStringValue"
    BudgetCheck
3120     defaultTemplate = app.GetUserPreferenceStringValue(preference)
3121     If Len(defaultTemplate) > 0 Then
3122         candidate = TryTemplate(defaultTemplate, tried)
3123         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3126             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (the default template)"
3127             FindTemplate = candidate
3128             Exit Function
        End If
    End If
3131     defaultTemplate = ""
3132     On Error Resume Next
    stepLabel = currentIdentity & ": FindTemplate GetDocumentTemplate"
    BudgetCheck
3135     defaultTemplate = app.GetDocumentTemplate(mode, "", 0, 0#, 0#)
3136     Err.Clear
3137     On Error GoTo 0
3138     If Len(tried) > 0 Then tried = tried & "; "
3139     tried = tried & "GetDocumentTemplate"
3140     If Len(defaultTemplate) > 0 Then
3141         candidate = TryTemplate(defaultTemplate, tried)
3142         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3145             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (GetDocumentTemplate)"
3146             FindTemplate = candidate
3147             Exit Function
        End If
    End If
    stepLabel = currentIdentity & ": FindTemplate GetUserPreferenceStringValue"
    BudgetCheck
3152     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": FindTemplate GetExecutablePath"
    BudgetCheck
3155     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": FindTemplate GetExtensionName"
    BudgetCheck
3158     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3161     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
3162     roots = folders
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3165     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
3166     For Each folder In Split(folders, ";")
3167         folder = Trim$(CStr(folder))
3168         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3171             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
3172             If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3175                 TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (in a template folder)"
3176                 FindTemplate = candidate
3177                 Exit Function
            End If
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3181             match = fs.BuildPath(folder, "*." & extension)
3182             If Len(tried) > 0 Then tried = tried & "; "
3183             tried = tried & match
    stepLabel = currentIdentity & ": FindTemplate FolderExists"
    BudgetCheck
3186             If fs.FolderExists(folder) Then
3187                 match = Dir$(match)
3188                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3191                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
3192                     If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3195                         TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (in a template folder)"
3196                         FindTemplate = candidate
3197                         Exit Function
                    End If
3199                     match = Dir$()
                Loop
            End If
        End If
    Next folder
    ' Not in the usual places: a recursive, case-insensitive search (depth 8, 20000 entries) of the File Locations folders, every
    ' %ProgramData%\SOLIDWORKS* folder, %ProgramFiles%\SOLIDWORKS Corp and %PUBLIC%; the standard file name wins.
3206     roots = roots & ProgramRoots(fs)
3207     If Len(EnvText("PUBLIC")) > 0 Then roots = roots & ";" & EnvText("PUBLIC")
3208     budget = TEMPLATE_SEARCH_BUDGET
3209     For Each folder In Split(roots, ";")
3210         folder = Trim$(CStr(folder))
3211         If Len(folder) > 0 And Len(hit) = 0 And budget > 0 Then
3212             If Len(tried) > 0 Then tried = tried & "; "
3213             tried = tried & folder & " (and below)"
3214             hit = FindByExt(fs, CStr(folder), extension, filename, 0, budget, firstAny)
        End If
    Next folder
3217     If Len(hit) = 0 Then hit = firstAny
3218     If Len(hit) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3221         TemplateSay kind & " template: " & fs.GetFileName(hit) & " (found by searching below the template and SolidWorks folders)"
3222         FindTemplate = hit
3223         Exit Function
    End If
3225     TemplateSay kind & " template: none found (looked in: " & tried & "); trying SolidWorks' own new document"
3226     hit = BuiltInDocument(kind)
3227     If Len(hit) > 0 Then
3228         FindTemplate = hit
3229         Exit Function
    End If
3231     If kind = "part" Then
3232         hit = MadePartTemplate(fs)
3233         If Len(hit) > 0 Then
3234             FindTemplate = hit
3235             Exit Function
        End If
    End If
3238     Err.Raise 5, , "SolidWorks has no " & kind & " template installed: run the SolidWorks installer > Modify and add templates"
End Function

Private Function ProgramRoots(ByVal fs As Object) As String
    ' ";" + every %ProgramData%\SOLIDWORKS* folder and %ProgramFiles%\SOLIDWORKS Corp (where SolidWorks keeps what it ships).
    Dim data As String, sub1 As Object, files As String, list As String
3244     On Error Resume Next
3245     data = EnvText("PROGRAMDATA")
3246     If Len(data) > 0 Then
    stepLabel = currentIdentity & ": ProgramRoots FolderExists"
    BudgetCheck
3249         If fs.FolderExists(data) Then
    stepLabel = currentIdentity & ": ProgramRoots GetFolder"
    BudgetCheck
3252             For Each sub1 In fs.GetFolder(data).SubFolders
    stepLabel = currentIdentity & ": ProgramRoots Name"
    BudgetCheck
3255                 If UCase$(Left$(sub1.Name, 10)) = "SOLIDWORKS" Then list = list & ";" & sub1.Path
            Next sub1
        End If
    End If
3259     files = EnvText("PROGRAMFILES")
3260     If Len(files) > 0 Then list = list & ";" & files & "\SOLIDWORKS Corp"
3261     Err.Clear
3262     ProgramRoots = list
End Function

Private Function FindByExt(ByVal fs As Object, ByVal path As String, ByVal ext As String, ByVal standard As String, ByVal depth As Long, ByRef budget As Long, ByRef firstAny As String) As String
    ' A recursive, case-insensitive search for *.ext (depth 8, a shared budget of entries): the file named standard wins wherever it is; else the first
    ' other one is left in firstAny.
    Dim fileItem As Object, dirItem As Object, hit As String
3269     On Error Resume Next
3270     If depth > 8 Or budget <= 0 Then Exit Function
    stepLabel = currentIdentity & ": FindByExt FolderExists"
    BudgetCheck
3273     If Not fs.FolderExists(path) Then Exit Function
    stepLabel = currentIdentity & ": FindByExt GetFolder"
    BudgetCheck
3276     For Each fileItem In fs.GetFolder(path).Files
3277         budget = budget - 1
    stepLabel = currentIdentity & ": FindByExt GetExtensionName"
    BudgetCheck
3280         If LCase$(fs.GetExtensionName(fileItem.Name)) = LCase$(ext) Then
    stepLabel = currentIdentity & ": FindByExt Name"
    BudgetCheck
3283             If LCase$(fileItem.Name) = LCase$(standard) Then
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3286                 FindByExt = fileItem.Path
3287                 Exit Function
            End If
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3291             If Len(firstAny) = 0 Then firstAny = fileItem.Path
        End If
    Next fileItem
    stepLabel = currentIdentity & ": FindByExt GetFolder"
    BudgetCheck
3296     For Each dirItem In fs.GetFolder(path).SubFolders
3297         budget = budget - 1
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3300         hit = FindByExt(fs, dirItem.Path, ext, standard, depth + 1, budget, firstAny)
3301         If Len(hit) > 0 Then
3302             FindByExt = hit
3303             Exit Function
        End If
3305         If budget <= 0 Then Exit Function
    Next dirItem
End Function

Private Function NewFromTemplate(ByVal template As String) As Object
    ' ISldWorks.NewDocument for a resolved template: a file path, or one of SolidWorks' own built-in new-document calls.
3311     Select Case template
        Case "<NewPart>"
    stepLabel = currentIdentity & ": NewFromTemplate NewPart"
    BudgetCheck
3315             Set NewFromTemplate = app.NewPart()
        Case "<NewAssembly>"
    stepLabel = currentIdentity & ": NewFromTemplate NewAssembly"
    BudgetCheck
3319             Set NewFromTemplate = app.NewAssembly()
        Case "<Empty>"
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3323             Set NewFromTemplate = app.NewDocument("", 0, 0#, 0#)
        Case "<EmptyDrawing>"
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3327             Set NewFromTemplate = app.NewDocument("", 12, 0.2794, 0.4318)
        Case Else
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3331             Set NewFromTemplate = app.NewDocument(template, 0, 0#, 0#)
    End Select
End Function

Private Function BuiltInDocument(ByVal kind As String) As String
    ' No template file anywhere (Default Templates empty and greyed out, 2026-12-01): SolidWorks' own new-document calls, each checked with one test
    ' document that is closed again. "" when none makes a document.
    Dim names As Variant, itemName As Variant, test As Object
3339     Select Case kind
        Case "part"
3341             names = Array("<NewPart>", "<Empty>")
        Case "assembly"
3343             names = Array("<NewAssembly>", "<Empty>")
        Case Else
3345             names = Array("<EmptyDrawing>")
    End Select
3347     For Each itemName In names
3348         Set test = Nothing
3349         On Error Resume Next
3350         Set test = NewFromTemplate(CStr(itemName))
3351         If Err.Number <> 0 Then
3352             TemplateSay kind & " template: " & CStr(itemName) & " gave nothing (" & PrivacyScrub(Err.Description) & ")"
3353             Err.Clear
        End If
3355         On Error GoTo 0
3356         If Not test Is Nothing Then
3357             On Error Resume Next
    stepLabel = currentIdentity & ": BuiltInDocument CloseDoc"
    BudgetCheck
3360             app.CloseDoc test.GetTitle()
3361             Err.Clear
3362             On Error GoTo 0
3363             TemplateSay kind & " template: SolidWorks' own " & CStr(itemName) & " made one test document: used for every recipe"
3364             BuiltInDocument = CStr(itemName)
3365             Exit Function
        End If
    Next itemName
End Function

Private Function MadePartTemplate(ByVal fs As Object) As String
    ' Last route for a part: open a part that ships with SolidWorks read-only, delete every feature after the origin so no body is left, and save it as
    ' FixtureBuilder-Part.prtdot in a template folder under the neutral output root (never under the user's folder).
    Dim source As String, budget As Long, firstAny As String, roots As String, folder As Variant, part As Object, feature As Object
    Dim afterOrigin As Boolean, e As Long, w As Long, outFolder As String, outFile As String, bodies As Variant
3375     On Error Resume Next
3376     budget = 2 * TEMPLATE_SEARCH_BUDGET
3377     roots = ProgramRoots(fs)
3378     For Each folder In Split(roots, ";")
3379         If Len(CStr(folder)) > 0 And Len(firstAny) = 0 Then FindByExt fs, CStr(folder), "sldprt", "", 0, budget, firstAny
    Next folder
3381     source = firstAny
3382     If Len(source) = 0 Then
3383         TemplateSay "part template: no part shipped with SolidWorks was found to make a template from"
3384         Exit Function
    End If
    stepLabel = currentIdentity & ": MadePartTemplate OpenDoc6"
    BudgetCheck
3388     Set part = app.OpenDoc6(source, swDocPART, 3, "", e, w)
3389     If part Is Nothing Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3392         TemplateSay "part template: could not open " & fs.GetFileName(source) & " (error " & CStr(e) & ")"
3393         Exit Function
    End If
    stepLabel = currentIdentity & ": MadePartTemplate ClearSelection2"
    BudgetCheck
3397     part.ClearSelection2 True
    stepLabel = currentIdentity & ": MadePartTemplate FirstFeature"
    BudgetCheck
3400     Set feature = part.FirstFeature()
3401     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": MadePartTemplate Select2" & " " & apiInputs & " " & callInputs
    BudgetCheck
3404         If afterOrigin Then feature.Select2 True, -1
    stepLabel = currentIdentity & ": MadePartTemplate GetTypeName2"
    BudgetCheck
3407         If feature.GetTypeName2() = "OriginProfileFeature" Then afterOrigin = True
    stepLabel = currentIdentity & ": MadePartTemplate GetNextFeature"
    BudgetCheck
3410         Set feature = feature.GetNextFeature()
    Loop
    stepLabel = currentIdentity & ": MadePartTemplate DeleteSelection2"
    BudgetCheck
3414     If Not part.Extension.DeleteSelection2(3) Then part.EditDelete
3415     Err.Clear
    stepLabel = currentIdentity & ": MadePartTemplate ForceRebuild3"
    BudgetCheck
3418     part.ForceRebuild3 False
    stepLabel = currentIdentity & ": MadePartTemplate GetBodies2"
    BudgetCheck
3421     bodies = part.GetBodies2(0, False)
3422     If Not IsEmpty(bodies) Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3425         TemplateSay "part template: " & fs.GetFileName(source) & " still has a body after its features were deleted; not used"
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3428         app.CloseDoc part.GetTitle()
3429         Exit Function
    End If
3431     outFolder = templateRoot & "\template"
3432     If Len(templateRoot) = 0 Or Len(PersonalWhy(outFolder, True)) > 0 Then
3433         TemplateSay "part template: no neutral folder to save the made template in"
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3436         app.CloseDoc part.GetTitle()
3437         Exit Function
    End If
3439     EnsureFolder fs, outFolder
3440     outFile = outFolder & "\FixtureBuilder-Part.prtdot"
    stepLabel = currentIdentity & ": MadePartTemplate SaveAs"
    BudgetCheck
3443     If Not part.Extension.SaveAs(outFile, 0, 1, Nothing, e, w) Then outFile = ""
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3446     app.CloseDoc part.GetTitle()
3447     Err.Clear
    stepLabel = currentIdentity & ": MadePartTemplate FileExists"
    BudgetCheck
3450     If Len(outFile) > 0 And fs.FileExists(outFile) Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3453         TemplateSay "part template: made FixtureBuilder-Part.prtdot from " & fs.GetFileName(source) & " (features deleted, no body)"
3454         MadePartTemplate = outFile
    Else
3456         TemplateSay "part template: saving the made template failed (error " & CStr(e) & ")"
    End If
End Function

Private Function PreflightOutput(ByVal fs As Object, ByVal target As String) As String
    ' Before the run folder is made: the neutral output folder must be writable. "" when it is, else the message that stops the run once, with the fix.
    Dim failure As String, number As Long, channel As Integer
3463     On Error Resume Next
3464     EnsureFolder fs, target
3465     If Err.Number = 0 Then
3466         channel = FreeFile
3467         Open target & "\.fixture-write-test" For Output As #channel
3468         Print #channel, "x"
3469         Close #channel
    stepLabel = currentIdentity & ": PreflightOutput DeleteFile"
    BudgetCheck
3472         If Err.Number = 0 Then fs.DeleteFile target & "\.fixture-write-test", True
    End If
3474     If Err.Number <> 0 Then
3475         number = Err.Number
3476         failure = PrivacyScrub(Err.Description)
3477         Err.Clear
3478         PreflightOutput = "The output folder cannot be written (" & failure & ", error " & Hex$(number) & "). Fix: choose a folder this Windows account can write to " & _
            "(the launcher's settings, or OUTPUT_FOLDER at the top of the macro), but not one in your user profile or OneDrive. Nothing was built."
    End If
3481     Err.Clear
End Function

Private Function PreflightWritable(ByVal fs As Object, ByVal folder As String) As String
    ' "" when one small file can be made and deleted in folder, else "error <hex number> <text>".
    Dim channel As Integer
3487     On Error Resume Next
3488     channel = FreeFile
3489     Open folder & "\.fixture-write-test" For Output As #channel
3490     Print #channel, "x"
3491     Close #channel
    stepLabel = currentIdentity & ": PreflightWritable DeleteFile"
    BudgetCheck
3494     If Err.Number = 0 Then fs.DeleteFile folder & "\.fixture-write-test", True
3495     If Err.Number <> 0 Then PreflightWritable = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3496     Err.Clear
End Function

Private Sub PreflightSay(ByVal folder As String, ByVal itemName As String, ByVal failure As String)
    ' One `preflight` log line: ok, or the error with its number in hex.
3501     AppendLog folder, "preflight", "preflight", 0, 0, "preflight: " & itemName & ": " & IIf(Len(failure) = 0, "ok", failure)
End Sub

Private Sub PreflightRun(ByVal folder As String, ByVal kinds As String)
    ' The short check before the first recipe (about 5 s), one log line each: the templates resolve, one throw-away part is made and closed without
    ' saving, STEP AP214 is set, the output folder and the Desktop are writable. Anything wrong is logged and the recipes still run: a precondition that
    ' would fail every recipe (no template at all, an output folder that cannot be written) has already stopped the run.
    Dim kind As Variant, failure As String, test As Object, fs As Object, desk As String, why As String
3509     Set fs = CreateObject("Scripting.FileSystemObject")
3510     For Each kind In Array("part", "assembly", "drawing")
3511         If InStr(kinds, CStr(kind)) > 0 Then
3512             failure = ""
3513             On Error Resume Next
3514             ResolveTemplate CStr(kind)
3515             If Err.Number <> 0 Then failure = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3516             Err.Clear
3517             On Error GoTo 0
3518             PreflightSay folder, CStr(kind) & " template", failure
        End If
    Next kind
3521     If InStr(kinds, "part") > 0 Then
3522         failure = ""
3523         On Error Resume Next
3524         Set test = NewFromTemplate(ResolveTemplate("part"))
3525         If Err.Number = 0 And test Is Nothing Then Err.Raise 5, , "no part was made"
    stepLabel = currentIdentity & ": PreflightRun CloseDoc"
    BudgetCheck
3528         If Err.Number = 0 Then app.CloseDoc test.GetTitle()
3529         If Err.Number <> 0 Then failure = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3530         Err.Clear
3531         On Error GoTo 0
3532         PreflightSay folder, "throw-away part", failure
    End If
3534     If InStr(kinds, "part") > 0 Or InStr(kinds, "assembly") > 0 Then
3535         failure = ""
    stepLabel = currentIdentity & ": PreflightRun GetUserPreferenceIntegerValue"
    BudgetCheck
3538         If app.GetUserPreferenceIntegerValue(78) <> 214 Then failure = "error 5 STEP AP214 is not set"
3539         PreflightSay folder, "STEP AP214", failure
    End If
3541     PreflightSay folder, "output folder", PreflightWritable(fs, folder)
3542     desk = DesktopFolder(why)
3543     If Len(desk) = 0 Then
3544         PreflightSay folder, "Desktop", "error 5 no Desktop folder: the zip will stay in the output folder"
    ElseIf Not fs.FolderExists(desk) Then
3546         PreflightSay folder, "Desktop", "error 5 the Desktop folder is missing: the zip will stay in the output folder"
    Else
3548         PreflightSay folder, "Desktop", PreflightWritable(fs, desk)
    End If
End Sub

Private Sub Require(ByVal value As Object, ByVal message As String)
3553     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
    BudgetCheck
3560     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
3561     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
3562     ExportGuard path
3563     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
3568     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
    BudgetCheck
3571     ext = LCase$(fs.GetExtensionName(path))
3572     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
    BudgetCheck
3575     If Not fs.FileExists(path) Then Exit Sub
3576     On Error Resume Next
3577     If ext = "dxf" Then
3578         text = SweepRead(path)
3579         If Err.Number = 0 Then
3580             cleaned = PrivacyScrub(text)
3581             If cleaned <> text Then SweepWrite path, cleaned
        End If
    Else
3584         problem = PdfGuard(path)
    End If
3586     If Err.Number <> 0 Then
3587         problem = "could not be checked"
3588         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
3590     Err.Clear
3591     On Error GoTo 0
3592     If Len(problem) > 0 Then
3593         If ext = "pdf" Then
3594             privateKept = True
3595             pdfPrivateReason = problem
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
    BudgetCheck
3598             NameHold fs.GetFileName(path), problem
3599             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & problem & "; held for the final privacy decision"
3600             Exit Sub
        End If
3602         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
3603         stepLabel = currentIdentity & ": pdf privacy check"
3604         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Sub NameHold(ByVal leaf As String, ByVal reason As String, Optional ByVal rawNames As String = "")
3609     If nameHolds Is Nothing Then Set nameHolds = CreateObject("Scripting.Dictionary")
3610     If nameHolds.Exists(leaf) Then
3611         If InStr(CStr(nameHolds(leaf)), reason) = 0 Then nameHolds(leaf) = CStr(nameHolds(leaf)) & "; " & reason
    Else
3613         nameHolds(leaf) = reason
    End If
3615     If nameFound Is Nothing Then Set nameFound = CreateObject("Scripting.Dictionary")
3616     If Len(rawNames) = 0 Then rawNames = NameValues(reason)
3617     If nameFound.Exists(leaf) Then
3618         If Len(rawNames) > 0 And InStr(CStr(nameFound(leaf)), rawNames) = 0 Then nameFound(leaf) = CStr(nameFound(leaf)) & IIf(Len(CStr(nameFound(leaf))) > 0, ", ", "") & rawNames
    Else
3620         nameFound(leaf) = rawNames
    End If
End Sub

Private Function PersonalNameList(ByVal path As String) As String
    Dim regex As Object, item As Object, words As Variant, word As Variant, result As String, data As String
3626     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PersonalNameList Global"
    BudgetCheck
3629     regex.Global = True
    stepLabel = currentIdentity & ": PersonalNameList IgnoreCase"
    BudgetCheck
3632     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PersonalNameList Pattern"
    BudgetCheck
3635     regex.Pattern = "(^|[\\/])Users[\\/]([^\\/]+)"
    stepLabel = currentIdentity & ": PersonalNameList Execute"
    BudgetCheck
3638     For Each item In regex.Execute(path)
    stepLabel = currentIdentity & ": PersonalNameList SubMatches"
    BudgetCheck
3641         word = CStr(item.SubMatches(1))
3642         If InStr("|public|default|all users|shared|", "|" & LCase$(CStr(word)) & "|") = 0 Then result = CStr(word)
    Next item
3644     data = AsciiLower(BytesAsLatin1(path, "utf-8"))
3645     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3646     For Each word In words
3647         If Len(CStr(word)) > 0 Then
3648             If NeedleInBytes(data, AsciiLower(BytesAsLatin1(CStr(word), "utf-8")), False, NameInsideComponents(LCase$(CStr(word)))) Then
3649                 If InStr(1, result, CStr(word), vbTextCompare) = 0 Then result = result & IIf(Len(result) > 0, ", ", "") & CStr(word)
            End If
        End If
    Next word
3653     PersonalNameList = result
End Function

Private Function NameValues(ByVal reason As String) As String
    Dim words As Variant, kinds As Variant, k As Long, result As String, seen As Object
3658     Set seen = CreateObject("Scripting.Dictionary")
3659     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3660     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
3661     For k = 0 To 4
3662         If Len(CStr(words(k))) > 0 And InStr(reason, CStr(kinds(k))) > 0 Then
3663             If Not seen.Exists(CStr(words(k))) Then
3664                 seen.Add CStr(words(k)), True
3665                 If Len(result) > 0 Then result = result & ", "
3666                 result = result & CStr(words(k))
            End If
        End If
    Next k
3670     NameValues = result
End Function

Private Function PlainPlace(ByVal reason As String) As String
    Dim note As Variant, parts As Variant, where As String, kinds As String, place As String
    Dim labels As String, joined As String, values As Variant, k As Long, result As String, seen As Object
3676     Set seen = CreateObject("Scripting.Dictionary")
3677     For Each note In Split(reason, "; ")
3678         parts = Split(CStr(note), " held ", 2)
3679         where = parts(0): kinds = ""
3680         If UBound(parts) > 0 Then kinds = " / " & parts(1) & " / "
3681         Select Case where
        Case "/Author", "dc:creator": place = "in the PDF's author field"
        Case "/Title", "dc:title": place = "in the PDF's title field"
        Case "/Subject", "dc:description": place = "in the PDF's subject field"
        Case "/Keywords", "pdf:Keywords": place = "in the PDF's keywords field"
        Case "/Creator", "xmp:CreatorTool": place = "in the PDF's creator field"
        Case "/Producer", "pdf:Producer": place = "in the PDF's producer field"
        Case "inside a content stream": place = "printed inside the drawing"
        Case "run folder": place = "in the saved file path (your run folder)"
        Case Else: place = "elsewhere in the PDF"
        End Select
3692         labels = ""
3693         If InStr(kinds, " / user name / ") > 0 Then labels = labels & "|your name"
3694         If InStr(kinds, " / profile folder / ") > 0 Then labels = labels & "|your profile folder name"
3695         If InStr(kinds, " / computer name / ") > 0 Then labels = labels & "|computer name"
3696         If InStr(kinds, " / domain / ") > 0 Then labels = labels & "|domain name"
3697         If InStr(kinds, " / logon server / ") > 0 Then labels = labels & "|logon server name"
3698         joined = ""
3699         If Len(labels) > 0 Then
3700             values = Split(Mid$(labels, 2), "|")
3701             For k = 0 To UBound(values)
3702                 If k > 0 Then
3703                     If k = UBound(values) Then
3704                         joined = joined & " and "
                    Else
3706                         joined = joined & ", "
                    End If
                End If
3709                 joined = joined & values(k)
            Next k
        End If
3712         If Len(joined) > 0 And joined <> "your name" Then place = place & ": " & joined
    stepLabel = currentIdentity & ": PlainPlace Exists"
    BudgetCheck
3715         If Not seen.Exists(place) Then
    stepLabel = currentIdentity & ": PlainPlace Add"
    BudgetCheck
3718             seen.Add place, True
3719             If Len(result) > 0 Then result = result & "; "
3720             result = result & place
        End If
    Next note
3723     PlainPlace = result
End Function

Private Sub NameFinish(ByVal folder As String)
    Dim tail As String, rowPos As Long, mitigationPos As Long, activeCount As Long, rowAllowed As Boolean
    Dim fs As Object, key As Variant, listing As String, count As Long, answer As Long, regex As Object, rows As Object, row As Object, leafRx As Object, leaf As Object, held As Boolean, prefix As String, updated As String, target As String, reason As String, destination As String, number As Long, moves As Object, movedKey As Variant
3729     Set fs = CreateObject("Scripting.FileSystemObject")
3730     namesAllowed = False
3731     If nameHolds Is Nothing Then Exit Sub
3732     For Each key In nameHolds.Keys
3733         If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then
3734             activeCount = activeCount + 1
3735             If Len(CStr(nameFound(key))) > 0 Then
3736                 count = count + 1
3737                 If count <= 15 Then listing = listing & CStr(key) & ": " & CStr(nameFound(key)) & " (" & PlainPlace(CStr(nameHolds(key))) & ")" & vbCrLf
            End If
        End If
    Next key
3741     If activeCount = 0 Then Exit Sub
3742     If count > 15 Then listing = listing & "+" & CStr(count - 15) & " more" & vbCrLf
    ' This one window deliberately displays names. No name list goes through a log or result writer.
3744     If count > 0 And Not IsUnattended() Then answer = CreateObject("WScript.Shell").Popup("These files still contain your name as SolidWorks wrote it:" & vbCrLf & listing & vbCrLf & "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload." & vbCrLf & "Cancel: keep them out of the zip, in the -private folder next to it (not deleted).", 120, "SolidWorks fixtures", vbOKCancel + vbDefaultButton2 + vbInformation)
3745     If answer = -1 Then AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: no answer in 120 s, kept private"
3746     namesAllowed = (answer = vbOK)
3747     listing = ""
3748     For Each key In nameHolds.Keys
3749         If fs.FileExists(fs.BuildPath(folder, CStr(key))) And Len(CStr(nameFound(key))) > 0 Then listing = listing & IIf(Len(listing) > 0, ", ", "") & CStr(key)
    Next key
3751     If count > 0 Then
3752         If namesAllowed Then
3753             AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: allowed for " & CStr(count) & " file(s); " & listing
        Else
3755             AppendLog folder, "setup", "name opt-in", 0, 0, "not allowed, " & CStr(count) & " file(s) kept private; " & listing
        End If
    End If
3758     Set regex = CreateObject("VBScript.RegExp")
3759     regex.Global = True
3760     regex.Pattern = "\{""id"":""([^""]+)"",""status"":""ok"",""error"":""[^""]*"",""files"":\[[^\]]*\]"
3761     Set rows = regex.Execute(resultRows)
3762     Set leafRx = CreateObject("VBScript.RegExp")
3763     leafRx.Global = True
3764     leafRx.Pattern = """([^""]+)"""
3765     For Each row In rows
3766         prefix = row.Value
3767         listing = Mid$(prefix, InStr(prefix, """files"":") + 8)
3768         held = False
3769         rowAllowed = namesAllowed
3770         reason = ""
3771         For Each leaf In leafRx.Execute(listing)
3772             key = CStr(leaf.SubMatches(0))
3773             If nameHolds.Exists(key) Then
3774                 held = True
3775                 If InStr(reason, CStr(nameHolds(key))) = 0 Then reason = reason & IIf(Len(reason) > 0, "; ", "") & CStr(nameHolds(key))
3776                 If Len(CStr(nameFound(key))) = 0 Then rowAllowed = False
            End If
        Next leaf
3779         If held Then
3780             If rowAllowed Then
3781                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept as written: the volunteer allowed their name (pdf " & reason & ")"
3782                 RecordMitigation "name-allowed", False, True
3783                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "mitigations: name-allowed=1"
3784                 rowPos = InStr(resultRows, prefix)
3785                 mitigationPos = InStr(rowPos + Len(prefix), resultRows, """mitigations"":{") + Len("""mitigations"":{")
3786                 If mitigationPos > Len("""mitigations"":{") Then
3787                     tail = Mid$(resultRows, mitigationPos)
3788                     resultRows = Left$(resultRows, mitigationPos - 1) & """name-allowed"":{""count"":1}" & IIf(Left$(tail, 1) = "}", "", ",") & tail
                End If
            Else
3791                 On Error GoTo MoveFailed
3792                 Set moves = Nothing
3793                 target = folder & "-private"
3794                 If Not fs.FolderExists(target) Then fs.CreateFolder target
3795                 Set moves = CreateObject("Scripting.Dictionary")
3796                 updated = prefix
3797                 For Each leaf In leafRx.Execute(listing)
3798                     key = CStr(leaf.SubMatches(0))
3799                     destination = fs.BuildPath(target, CStr(key))
3800                     number = 2
3801                     Do While fs.FileExists(destination)
3802                         destination = fs.BuildPath(target, fs.GetBaseName(CStr(key)) & " (" & CStr(number) & ")." & fs.GetExtensionName(CStr(key)))
3803                         number = number + 1
                    Loop
3805                     fs.MoveFile fs.BuildPath(folder, CStr(key)), destination
3806                     moves.Add CStr(key), destination
3807                     updated = Replace(updated, Quote(CStr(key)), Quote(fs.GetFileName(destination) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"))
                Next leaf
3809                 updated = Replace(updated, "{""id"":", "{""private"":true,""id"":")
3810                 resultRows = Replace(resultRows, prefix, updated)
3811                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept private: the pdf " & reason & "; moved to " & fs.GetFileName(target) & "; not in the zip and not published"
3812                 NamePrivateCount CStr(row.SubMatches(0))
            End If
        End If
NameNextRow:
3816         On Error GoTo 0
    Next row
3818     For Each key In nameHolds.Keys
3819         If Not namesAllowed Or Len(CStr(nameFound(key))) = 0 Then
3820             If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & CStr(key)
        End If
    Next key
3823     resultRows = Replace(resultRows, """name_opt_in"":false", """name_opt_in"":" & IIf(namesAllowed, "true", "false"))
3824     WriteUtf8 fs.BuildPath(folder, "results.json"), "[" & resultRows & "]"
3825     Exit Sub
MoveFailed:
3827     reason = Err.Description
3828     On Error Resume Next
3829     If Not moves Is Nothing Then
3830         For Each movedKey In moves.Keys
3831             fs.MoveFile CStr(moves(movedKey)), fs.BuildPath(folder, CStr(movedKey))
        Next movedKey
    End If
3834     On Error GoTo 0
3835     updated = Left$(prefix, InStr(prefix, Quote("files") & ":") + Len(Quote("files") & ":") - 1) & listing
3836     updated = Replace(updated, Quote("status") & ":" & Quote("ok"), Quote("status") & ":" & Quote("failed"))
3837     updated = Replace(updated, Quote("error") & ":" & Quote(""), Quote("error") & ":" & Quote("kept in place, not zipped: could not move to the -private folder (" & reason & ")"))
3838     resultRows = Replace(resultRows, prefix, updated)
3839     tail = NameCleanupFailed(fs, folder, listing, leafRx)
3840     If Len(tail) = 0 Then tail = "private move failed"
3841     If Len(tail) > 0 Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & tail
3842     Err.Clear
3843     Resume NameNextRow
End Sub

Private Function NameCleanupFailed(ByVal fs As Object, ByVal folder As String, ByVal listing As String, ByVal leafRx As Object) As String
    Dim leaf As Object, key As String, failed As String
3848     On Error Resume Next
3849     For Each leaf In leafRx.Execute(listing)
3850         key = CStr(leaf.SubMatches(0))
3851         If fs.FileExists(fs.BuildPath(folder, key)) Then failed = failed & IIf(Len(failed) > 0, ", ", "") & key
3852         If Err.Number <> 0 Then
3853             failed = failed & IIf(Len(failed) > 0, ", ", "") & key
3854             Err.Clear
        End If
    Next leaf
3857     NameCleanupFailed = failed
End Function

Private Function PdfBigEndianHit(ByVal data As String, ByVal word As String, ByVal wholeWord As Boolean) As Boolean
    ' Swap only the short needle, not millions of file bytes; the zero byte belongs to the preceding BE character.
    Dim little As String, needle As String, i As Long, pos As Long, before As String, after As String
3863     little = BytesAsLatin1(word, "unicode")
3864     For i = 1 To Len(little) - 1 Step 2
3865         needle = needle & Mid$(little, i + 1, 1) & Mid$(little, i, 1)
    Next i
3867     needle = AsciiLower(needle)
3868     If Len(needle) = 0 Then Exit Function
3869     pos = InStr(1, data, needle, vbBinaryCompare)
3870     Do While pos > 0
3871         before = ""
3872         after = ""
3873         If pos > 2 Then
3874             If Mid$(data, pos - 2, 1) = ChrW(0) Then before = Mid$(data, pos - 1, 1)
        End If
3876         If pos + Len(needle) < Len(data) Then
3877             If Mid$(data, pos + Len(needle), 1) = ChrW(0) Then after = Mid$(data, pos + Len(needle) + 1, 1)
        End If
3879         If wholeWord Then
3880             If Not IsAsciiAlnum(before) And Not IsAsciiAlnum(after) Then PdfBigEndianHit = True: Exit Function
        Else
3882             If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then PdfBigEndianHit = True: Exit Function
        End If
3884         pos = InStr(pos + 1, data, needle, vbBinaryCompare)
    Loop
End Function

Private Function PdfKind(ByVal data As String) As String
    Dim words As Variant, kinds As Variant, k As Long, word As String, f As Variant, scan As String
3890     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3891     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
3892     scan = AsciiLower(data)
3893     For k = 0 To 4
3894         word = CStr(words(k))
3895         If Len(word) > 0 Then
3896             For Each f In Array(word, LCase$(word), UCase$(word))
3897                 If NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "utf-8")), False, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "unicode")), True, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(AnsiAsLatin1(CStr(f))), False, NameInsideComponents(LCase$(word))) Or PdfBigEndianHit(scan, CStr(f), NameInsideComponents(LCase$(word))) Then
3898                     If InStr(PdfKind, CStr(kinds(k))) = 0 Then PdfKind = PdfKind & IIf(Len(PdfKind) > 0, " / ", "") & CStr(kinds(k))
3899                     Exit For
                End If
            Next f
        End If
    Next k
End Function

Private Function PdfXmpDecoded(ByVal value As String, ByRef invalid As Boolean) As String
    Dim i As Long, finish As Long, token As String, digits As String, result As String, ch As String
    Dim code As Double, radix As Long, digit As Long, k As Long, wide As String
3909     invalid = False
3910     i = 1
3911     Do While i <= Len(value)
3912         ch = Mid$(value, i, 1)
3913         If ch = "&" Then
3914             finish = InStr(i + 1, value, ";")
3915             If finish = 0 Then GoTo InvalidReference
3916             token = Mid$(value, i + 1, finish - i - 1)
3917             Select Case token
                Case "amp": ch = "&"
                Case "lt": ch = "<"
                Case "gt": ch = ">"
                Case "quot": ch = ChrW(34)
                Case "apos": ch = "'"
                Case Else
3924                     radix = 10
3925                     If Left$(token, 1) <> "#" Then GoTo InvalidReference
3926                     digits = Mid$(token, 2)
3927                     If Left$(digits, 1) = "x" Then radix = 16: digits = Mid$(digits, 2)
3928                     If Len(digits) = 0 Then GoTo InvalidReference
3929                     code = 0
3930                     For k = 1 To Len(digits)
3931                         digit = InStr(1, "0123456789abcdef", LCase$(Mid$(digits, k, 1)), vbBinaryCompare) - 1
3932                         If digit < 0 Or digit >= radix Then GoTo InvalidReference
3933                         code = code * radix + digit
3934                         If code > 1114111 Then GoTo InvalidReference
                    Next k
3936                     If Not (code = 9 Or code = 10 Or code = 13 Or (code >= 32 And code <= 55295) Or (code >= 57344 And code <= 65533) Or code >= 65536) Then GoTo InvalidReference
3937                     If code < 65536 Then
3938                         wide = ChrW(IIf(code > 32767, code - 65536, code))
                    Else
3940                         code = code - 65536
3941                         wide = ChrW(55296 + Int(code / 1024) - 65536) & ChrW(56320 + (CLng(code) Mod 1024) - 65536)
                    End If
3943                     ch = BytesAsLatin1(wide, "utf-8")
            End Select
3945             i = finish
        End If
3947         result = result & ch
3948         i = i + 1
    Loop
3950     PdfXmpDecoded = result
3951     Exit Function
InvalidReference:
3953     invalid = True
End Function

Private Function PdfDecoded(ByVal value As String) As String
    Dim i As Long, c As String, result As String, digits As String, code As Long, k As Long
3958     i = 2
3959     Do While i < Len(value)
3960         c = Mid$(value, i, 1)
3961         If Left$(value, 1) = "<" Then
3962             If InStr("0123456789abcdefABCDEF", c) > 0 Then digits = digits & c
        ElseIf c = "\" Then
3964             i = i + 1
3965             c = Mid$(value, i, 1)
3966             If c >= "0" And c <= "7" Then
3967                 code = 0
3968                 k = 0
3969                 Do While i < Len(value) And k < 3
3970                     c = Mid$(value, i, 1)
3971                     If c < "0" Or c > "7" Then Exit Do
3972                     code = code * 8 + CLng(c)
3973                     i = i + 1
3974                     k = k + 1
                Loop
3976                 result = result & ChrW(code And 255)
3977                 i = i - 1
            Else
3979                 If c = vbCr Or c = vbLf Then
3980                     If c = vbCr And Mid$(value, i + 1, 1) = vbLf Then i = i + 1
                Else
3982                     If c = "n" Then c = vbLf
3983                     If c = "r" Then c = vbCr
3984                     If c = "t" Then c = vbTab
3985                     If c = "b" Then c = ChrW(8)
3986                     If c = "f" Then c = ChrW(12)
3987                     result = result & c
                End If
            End If
        Else
3991             result = result & c
        End If
3993         i = i + 1
    Loop
3995     If Left$(value, 1) = "<" Then
3996         If Len(digits) Mod 2 = 1 Then digits = digits & "0"
3997         For i = 1 To Len(digits) Step 2
3998             result = result & ChrW(CLng("&H" & Mid$(digits, i, 2)))
        Next i
    End If
4001     If Left$(result, 2) = ChrW(254) & ChrW(255) Then
4002         digits = ""
4003         For i = 3 To Len(result) - 1 Step 2
4004             digits = digits & Mid$(result, i + 1, 1) & Mid$(result, i, 1)
        Next i
4006         result = digits
    End If
4008     PdfDecoded = result
End Function

Private Function PdfInStream(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, finish As Long
4013     start = InStrRev(Left$(data, pos), "stream" & vbLf)
4014     If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
4015     Do While start > 1
4016         If Not IsAsciiAlnum(Mid$(data, start - 1, 1)) Then Exit Do
4017         finish = start - 1
4018         start = InStrRev(Left$(data, finish), "stream" & vbLf)
4019         If start = 0 Then start = InStrRev(Left$(data, finish), "stream" & vbCr)
    Loop
4021     If start > 0 Then
4022         finish = InStr(start, data, "endstream")
4023         PdfInStream = (finish = 0 Or pos < finish)
    End If
End Function

Private Function PdfNameDecoded(ByVal itemName As String) As String
    ' Decodes #xx escapes in a PDF name; the invalid-hex form keeps its # so it never matches a known key.
    Dim i As Long, result As String, code As String
4030     i = 1
4031     Do While i <= Len(itemName)
4032         code = Mid$(itemName, i + 1, 2)
4033         If Mid$(itemName, i, 1) = "#" And code Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
4034             result = result & ChrW(CLng("&H" & code))
4035             i = i + 3
        Else
4037             result = result & Mid$(itemName, i, 1)
4038             i = i + 1
        End If
    Loop
4041     PdfNameDecoded = result
End Function

Private Function PdfLiteralEnd(ByVal data As String, ByVal start As Long, ByVal limit As Long) As Long
    ' 1-based position of the ")" that closes the literal string opened at start (nested parentheses counted, backslash escapes skipped); 0 when it never closes.
    Dim depth As Long, i As Long, c As String
4047     i = start
4048     Do While i <= limit
4049         c = Mid$(data, i, 1)
4050         If c = "\" Then
4051             i = i + 1
        ElseIf c = "(" Then
4053             depth = depth + 1
        ElseIf c = ")" Then
4055             depth = depth - 1
4056             If depth = 0 Then PdfLiteralEnd = i: Exit Function
        End If
4058         i = i + 1
    Loop
End Function

Private Function PdfDictionaryBefore(ByVal data As String, ByVal keyword As Long) As String
    ' The dictionary (nested ones included) that ends just before the "stream" keyword at keyword; "" when none does.
    Dim head As String, depth As Long, i As Long, pair As String
4065     head = RTrim$(Left$(data, keyword - 1))
4066     If Right$(head, 2) <> ">>" Then Exit Function
4067     depth = 1
4068     i = Len(head) - 2
4069     Do While i > 1 And depth > 0
4070         pair = Mid$(head, i - 1, 2)
4071         If pair = ">>" Then depth = depth + 1: i = i - 1
4072         If pair = "<<" Then depth = depth - 1: i = i - 1
4073         If depth > 0 Then i = i - 1
    Loop
4075     If depth <> 0 Then Exit Function
4076     PdfDictionaryBefore = Mid$(head, i)
End Function

Private Function PdfPlainMetadata(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, head As String, regex As Object
4081     If Not PdfInStream(data, pos) Then Exit Function
4082     start = InStrRev(Left$(data, pos), "stream")
4083     head = PdfDictionaryBefore(data, start)
4084     If Len(head) = 0 Then Exit Function
4085     head = PdfNameDecoded(head)
4086     Set regex = CreateObject("VBScript.RegExp")
4087     regex.Pattern = "/Type\s*/Metadata\b"
4088     If Not regex.Test(head) Then Exit Function
4089     regex.Pattern = "/Filter\b"
4090     If regex.Test(head) Then Exit Function
4091     PdfPlainMetadata = True
End Function

Private Function PdfClass(ByVal dictionary As String) As String
    ' "/Type /Page /Filter /FlateDecode" of a dictionary: only names from a short list of structural ones are ever written (any other is "/other"), never a value.
    Dim regex As Object, found As Object, typeName As String, filterName As String
4097     dictionary = PdfNameDecoded(dictionary)
4098     Set regex = CreateObject("VBScript.RegExp")
4099     regex.Pattern = "/Type\s*/([A-Za-z0-9]+)"
4100     Set found = regex.Execute(dictionary)
4101     If found.Count = 0 Then
4102         typeName = "no /Type"
    Else
4104         typeName = CStr(found(0).SubMatches(0))
4105         If InStr("|Metadata|ObjStm|XObject|Page|Pages|Catalog|Font|FontDescriptor|XRef|Annot|ExtGState|Pattern|Group|", "|" & typeName & "|") = 0 Then typeName = "other"
4106         typeName = "/Type /" & typeName
    End If
4108     regex.Pattern = "/Filter\s*\[?\s*/([A-Za-z0-9]+)"
4109     Set found = regex.Execute(dictionary)
4110     If found.Count = 0 Then
4111         filterName = "no /Filter"
    Else
4113         filterName = CStr(found(0).SubMatches(0))
4114         If InStr("|FlateDecode|ASCIIHexDecode|ASCII85Decode|LZWDecode|DCTDecode|", "|" & filterName & "|") = 0 Then filterName = "other"
4115         filterName = "/Filter /" & filterName
    End If
4117     PdfClass = typeName & " " & filterName
End Function

Private Function PdfSpot(ByVal data As String, ByVal pos As Long) As String
    ' Where a hit is, without the hit: its byte offset, and the object holding it (a stream: its dictionary's /Type and /Filter; a plain object: its /Type and /Filter;
    ' else the header, a cross-reference table or the trailer).
    Dim start As Long, dictionary As String, regex As Object, found As Object, last As Long, closeAt As Long, objectEnd As Long
4124     PdfSpot = IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "byte " & CStr(pos - 1) & " of " & CStr(Len(data))
4125     If Len(pdfSpotScope) > 0 Then Exit Function
4126     If PdfInStream(data, pos) Then
4127         start = InStrRev(Left$(data, pos), "stream" & vbLf)
4128         If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
4129         If start = 0 Then
4130             PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
        Else
4132             dictionary = PdfDictionaryBefore(data, start)
4133             If Len(dictionary) = 0 Then
4134                 PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
            Else
4136                 PdfSpot = PdfSpot & ", in a stream, " & PdfClass(dictionary)
            End If
        End If
4139         Exit Function
    End If
4141     Set regex = CreateObject("VBScript.RegExp")
4142     regex.Global = True
4143     regex.Pattern = "\b\d+\s+\d+\s+obj\b"
4144     Set found = regex.Execute(Left$(data, pos))
4145     If found.Count = 0 Then
4146         PdfSpot = PdfSpot & ", before the first object (the header)"
4147         Exit Function
    End If
4149     last = found(found.Count - 1).FirstIndex + found(found.Count - 1).Length + 1
4150     closeAt = InStr(last, data, "endobj")
4151     If closeAt > 0 And closeAt < pos Then
4152         PdfSpot = PdfSpot & ", between objects (the cross-reference table or the trailer)"
4153         Exit Function
    End If
4155     objectEnd = last + 4096
4156     If closeAt > 0 And closeAt < objectEnd Then objectEnd = closeAt
4157     PdfSpot = PdfSpot & ", in an object, " & PdfClass(Mid$(data, last, objectEnd - last))
End Function

Private Function PdfKindRegion(ByVal data As String) As Long
    ' The 1-based position where the first name PdfKind finds in data ends: found by 768-byte window, then by halving the window (1 when none does or the data is over 256 KB).
    Dim start As Long, windowText As String, low As Long, high As Long, middle As Long
4163     PdfKindRegion = 1
4164     If Len(data) > 262144 Then Exit Function
4165     For start = 1 To Len(data) Step 512
4166         windowText = Mid$(data, start, 768)
4167         If Len(PdfKind(windowText)) > 0 Then
4168             low = 1
4169             high = Len(windowText)
4170             Do While low < high
4171                 middle = (low + high) \ 2
4172                 If Len(PdfKind(Left$(windowText, middle))) > 0 Then
4173                     high = middle
                Else
4175                     low = middle + 1
                End If
            Loop
4178             PdfKindRegion = start + low - 1
4179             Exit Function
        End If
    Next start
End Function

Private Sub PdfAddSpot(ByVal kind As String, ByVal data As String, ByVal pos As Long)
    ' Remember an unexplained ("elsewhere") hit: its kind and where it is. PdfLogSpots writes them once the decode helper has run, so each line says the helper's real status.
4186     pdfSpots = pdfSpots & kind & "|" & PdfSpot(data, pos) & vbLf
End Sub

Private Sub PdfLogSpots()
    Dim entry As Variant, cut As Long
4191     For Each entry In Split(pdfSpots, vbLf)
4192         If Len(CStr(entry)) > 0 Then
4193             cut = InStr(CStr(entry), "|")
4194             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at " & Mid$(CStr(entry), cut + 1) & " held " & Left$(CStr(entry), cut - 1) & "; decode helper " & scanHelperStatus
        End If
    Next entry
4197     pdfSpots = ""
End Sub

Private Function PdfPlan(ByVal data As String, ByRef cleaned As String, ByRef unsafe As Boolean) As String
    Dim outside As String, fieldStack As Collection, allowed As Boolean, invalidReference As Boolean, decodedKind As String
    Dim streamSpans As Object, streamAt As Long, skipTo As Long, literalEnd As Long, literalLimit As Long, inRaw As Boolean, keyName As String
    Dim regex As Object, found As Object, item As Object, value As String, kind As String, where As String, notes As String, pos As Long, replacement As String, field As String, node As Object, nodes As Object, packet As Object, packets As Object
4204     cleaned = data
4205     unsafe = False
4206     On Error GoTo PlanStopped
4207     pdfPhase = "string scan"
4208     Set regex = CreateObject("VBScript.RegExp")
4209     regex.Global = True
4210     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
4211     Set streamSpans = regex.Execute(data)
4212     regex.Pattern = "(/([A-Za-z0-9#]+)\s*)?(\(|<([0-9a-fA-F\s]*)>)"
4213     Set found = regex.Execute(data)
4214     skipTo = 0
4215     For Each item In found
4216         If item.FirstIndex < skipTo Then GoTo StringDone
4217         value = CStr(item.SubMatches(2))
4218         pos = item.FirstIndex + Len(item.Value) - Len(value) + 1
4219         If value = "(" Then
            ' A real scanner: nested parentheses and backslash escapes. Inside a raw stream it stops at the stream's end.
4221             literalLimit = Len(data)
4222             inRaw = False
4223             Do While streamAt < streamSpans.Count
4224                 If streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length >= pos Then Exit Do
4225                 streamAt = streamAt + 1
            Loop
4227             If streamAt < streamSpans.Count Then
4228                 If streamSpans.Item(streamAt).FirstIndex < pos Then inRaw = True: literalLimit = streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length
            End If
4230             literalEnd = PdfLiteralEnd(data, pos, literalLimit)
4231             If literalEnd = 0 Then
4232                 If inRaw Then
4233                     skipTo = literalLimit
4234                     GoTo StringDone
                End If
4236                 If Len(notes) > 0 Then notes = notes & "; "
4237                 kind = PdfKind(data)
4238                 If Len(kind) = 0 Then kind = "an unknown name kind"
4239                 notes = notes & "elsewhere held " & kind
4240                 PdfAddSpot kind, data, pos
4241                 unsafe = True
4242                 Exit For
            End If
4244             value = Mid$(data, pos, literalEnd - pos + 1)
4245             skipTo = literalEnd
        End If
4247         kind = PdfKind(PdfDecoded(value))
4248         If Len(kind) > 0 Then
4249             keyName = PdfNameDecoded(CStr(item.SubMatches(1)))
4250             where = "/" & keyName
4251             If InStr("|Author|Title|Creator|Producer|Subject|Keywords|", "|" & keyName & "|") = 0 Or Len(keyName) = 0 Then where = "elsewhere": unsafe = True
4252             If InStrRev(Left$(data, item.FirstIndex), "<<") <= InStrRev(Left$(data, item.FirstIndex), ">>") Then where = "elsewhere": unsafe = True
4253             If PdfInStream(data, pos) Then where = "inside a content stream": unsafe = True
4254             If Len(notes) > 0 Then notes = notes & "; "
4255             notes = notes & where & " held " & kind
4256             If where = "elsewhere" Then PdfAddSpot kind, data, pos
4257             If where <> "inside a content stream" And where <> "elsewhere" Then
4258                 replacement = "(" & String$(Len(value) - 2, "x") & ")"
4259                 If Left$(value, 1) = "<" Then replacement = "<" & String$(Len(value) - 2, "0") & ">"
4260                 Mid$(cleaned, pos, Len(value)) = replacement
            End If
        End If
StringDone:
    Next item
4265     pdfPhase = "xmp scan"
4266     regex.Pattern = "<(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)\b[\s\S]*?</(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)>"
4267     Set packets = regex.Execute(data)
4268     For Each packet In packets
4269         regex.Pattern = "<[^>]*>|[^<]+"
4270         Set nodes = regex.Execute(packet.Value)
4271         field = "elsewhere"
4272         Set fieldStack = New Collection
4273         For Each node In nodes
4274             value = node.Value
4275             decodedKind = PdfKind(PdfXmpDecoded(value, invalidReference))
4276             If invalidReference Then
4277                 If Len(notes) > 0 Then notes = notes & "; "
4278                 notes = notes & "elsewhere held an unknown name kind"
4279                 PdfAddSpot "an unknown name kind", data, packet.FirstIndex + node.FirstIndex + 1
4280                 unsafe = True
            End If
4282             If Left$(value, 1) = "<" Then
4283                 If Len(decodedKind) > 0 Then
4284                     If Len(notes) > 0 Then notes = notes & "; "
4285                     notes = notes & "elsewhere held " & decodedKind
4286                     PdfAddSpot decodedKind, data, packet.FirstIndex + node.FirstIndex + 1
4287                     unsafe = True
                End If
4289                 If Left$(value, 2) = "</" Then
4290                     field = "elsewhere"
4291                     If fieldStack.Count > 0 Then
4292                         field = CStr(fieldStack(fieldStack.Count))
4293                         fieldStack.Remove fieldStack.Count
                    End If
                ElseIf Left$(value, 2) <> "<?" And Left$(value, 2) <> "<!" And Right$(value, 2) <> "/>" Then
4296                     fieldStack.Add field
4297                     allowed = False
4298                     For Each item In Array("dc:creator", "xmp:CreatorTool", "pdf:Producer", "dc:title", "dc:description", "pdf:Keywords")
4299                         regex.Pattern = "^<" & CStr(item) & "(\s|>|/)"
4300                         If regex.Test(value) Then field = CStr(item): allowed = True
                    Next item
4302                     If Not allowed Then
4303                         regex.Pattern = "^<rdf:(Seq|Bag|Alt|li)\b"
4304                         If Not regex.Test(value) Then field = "elsewhere"
                    End If
                End If
            Else
4308                 kind = decodedKind
4309                 If Len(kind) > 0 Then
4310                     pos = packet.FirstIndex + node.FirstIndex + 1
4311                     where = field
4312                     If PdfInStream(data, pos) And Not PdfPlainMetadata(data, pos) Then where = "inside a content stream"
4313                     If Len(notes) > 0 Then notes = notes & "; "
4314                     notes = notes & where & " held " & kind
4315                     If where = "elsewhere" Then PdfAddSpot kind, data, pos
4316                     If where = "elsewhere" Or where = "inside a content stream" Then
4317                         unsafe = True
                    Else
4319                         Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")
                    End If
                End If
            End If
        Next node
    Next packet
4325     pdfPhase = "stream scan"
4326     outside = cleaned
4327     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
4328     For Each item In regex.Execute(cleaned)
4329         kind = PdfKind(item.Value)
4330         If Len(kind) > 0 Then
4331             If Len(notes) > 0 Then notes = notes & "; "
4332             notes = notes & "inside a content stream held " & kind
4333             If PdfPlainMetadata(data, item.FirstIndex + 8) Then
4334                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream /Type /Metadata no filter held " & kind & "; decode helper " & scanHelperStatus
            Else
4336                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held " & kind & "; decode helper " & scanHelperStatus
            End If
4338             unsafe = True
        End If
4340         Mid$(outside, item.FirstIndex + 1, Len(item.Value)) = String$(Len(item.Value), ChrW(0))
    Next item
4342     pdfPhase = "outside scan"
4343     kind = PdfKind(outside)
4344     If Len(kind) > 0 Then
4345         If Len(notes) > 0 Then notes = notes & "; "
4346         notes = notes & "elsewhere held " & kind
4347         PdfAddSpot kind, data, PdfKindRegion(outside)
4348         unsafe = True
    End If
4350     PdfPlan = notes
4351     Exit Function
PlanStopped:
    ' The check itself stopped (an error in the step named by pdfPhase): an unexplained hit, held, and the caller still runs the decode helper.
4354     pdfFailure = "the " & pdfPhase & " step stopped with error " & CStr(Err.Number) & " at line " & CStr(Erl) & " (" & CleanError(Err.Description) & ")"
4355     Err.Clear
4356     unsafe = True
4357     If Len(notes) > 0 Then notes = notes & "; "
4358     notes = notes & "elsewhere held an unknown name kind"
4359     pdfSpots = pdfSpots & "an unknown name kind|" & IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "the " & pdfPhase & " step stopped with error" & vbLf
4360     Resume PlanDone
PlanDone:
4362     PdfPlan = notes
End Function

Private Sub PdfWrite(ByVal path As String, ByVal data As String)
    Dim stream As Object
4367     Set stream = CreateObject("ADODB.Stream")
4368     stream.Type = 2
4369     stream.Charset = "iso-8859-1"
4370     stream.Open
4371     stream.WriteText data
4372     stream.SaveToFile path, 2
4373     stream.Close
End Sub

Private Function ZlibPow2(ByVal n As Long) As Long
4377     ZlibPow2 = CLng(2 ^ n)
End Function

Private Function ZlibBits(ByVal need As Long) As Long
    ' The next need bits of the deflate stream, least significant first (the same reading as zlib's puff.c).
    Dim value As Long
4383     value = zlibBitBuf
4384     Do While zlibBitCnt < need
4385         If zlibPos > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4386         value = value Or (CLng(zlibIn(zlibPos)) * ZlibPow2(zlibBitCnt))
4387         zlibPos = zlibPos + 1
4388         zlibBitCnt = zlibBitCnt + 8
    Loop
4390     zlibBitBuf = value \ ZlibPow2(need)
4391     zlibBitCnt = zlibBitCnt - need
4392     ZlibBits = value And (ZlibPow2(need) - 1)
End Function

Private Sub ZlibPut(ByVal b As Long)
4396     If zlibOutLen >= zlibLimit Then Err.Raise 5, , "inflate: size"
4397     If zlibOutLen > UBound(zlibOut) Then ReDim Preserve zlibOut(0 To zlibOutLen * 2 + 1023)
4398     zlibOut(zlibOutLen) = CByte(b)
4399     zlibOutLen = zlibOutLen + 1
End Sub

Private Function ZlibBuild(ByRef count() As Long, ByRef symbol() As Long, ByVal start As Long, ByVal n As Long) As Long
    ' A canonical Huffman code from the lengths zlibLens(start ...): count per length, symbols in order. Returns the unused code space (0 = complete).
    Dim offs(0 To 15) As Long, i As Long, slack As Long
4405     For i = 0 To 15
4406         count(i) = 0
    Next i
4408     For i = 0 To n - 1
4409         count(zlibLens(start + i)) = count(zlibLens(start + i)) + 1
    Next i
4411     slack = 1
4412     For i = 1 To 15
4413         slack = slack * 2 - count(i)
4414         If slack < 0 Then Err.Raise 5, , "inflate: over-subscribed code"
    Next i
4416     offs(1) = 0
4417     For i = 1 To 14
4418         offs(i + 1) = offs(i) + count(i)
    Next i
4420     For i = 0 To n - 1
4421         If zlibLens(start + i) <> 0 Then
4422             symbol(offs(zlibLens(start + i))) = i
4423             offs(zlibLens(start + i)) = offs(zlibLens(start + i)) + 1
        End If
    Next i
4426     ZlibBuild = slack
End Function

Private Function ZlibDecode(ByRef count() As Long, ByRef symbol() As Long) As Long
    Dim code As Long, first As Long, idx As Long, length As Long, cnt As Long
4431     For length = 1 To 15
4432         code = code Or ZlibBits(1)
4433         cnt = count(length)
4434         If code - cnt < first Then
4435             ZlibDecode = symbol(idx + (code - first))
4436             Exit Function
        End If
4438         idx = idx + cnt
4439         first = (first + cnt) * 2
4440         code = code * 2
    Next length
4442     Err.Raise 5, , "inflate: bad code"
End Function

Private Sub ZlibCodes()
    Dim sym As Long, length As Long, dist As Long, k As Long
    Dim lenBase As Variant, lenExtra As Variant, distBase As Variant, distExtra As Variant
4448     lenBase = Array(3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258)
4449     lenExtra = Array(0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0)
4450     distBase = Array(1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577)
4451     distExtra = Array(0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13)
4452     Do
4453         sym = ZlibDecode(zlibLenCount, zlibLenSym)
4454         If sym < 256 Then
4455             ZlibPut sym
        ElseIf sym = 256 Then
4457             Exit Do
        Else
4459             sym = sym - 257
4460             If sym >= 29 Then Err.Raise 5, , "inflate: bad length symbol"
4461             length = CLng(lenBase(sym)) + ZlibBits(CLng(lenExtra(sym)))
4462             sym = ZlibDecode(zlibDistCount, zlibDistSym)
4463             If sym >= 30 Then Err.Raise 5, , "inflate: bad distance symbol"
4464             dist = CLng(distBase(sym)) + ZlibBits(CLng(distExtra(sym)))
4465             If dist > zlibOutLen Then Err.Raise 5, , "inflate: distance too far back"
4466             For k = 1 To length
4467                 ZlibPut zlibOut(zlibOutLen - dist)
            Next k
        End If
    Loop
End Sub

Private Sub ZlibStored()
    Dim length As Long, k As Long
4475     zlibBitBuf = 0
4476     zlibBitCnt = 0
4477     If zlibPos + 3 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4478     length = CLng(zlibIn(zlibPos)) + CLng(zlibIn(zlibPos + 1)) * 256&
4479     If (length Xor (CLng(zlibIn(zlibPos + 2)) + CLng(zlibIn(zlibPos + 3)) * 256&)) <> 65535 Then Err.Raise 5, , "inflate: stored block length"
4480     zlibPos = zlibPos + 4
4481     If zlibPos + length - 1 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4482     For k = 1 To length
4483         ZlibPut zlibIn(zlibPos)
4484         zlibPos = zlibPos + 1
    Next k
End Sub

Private Sub ZlibFixed()
    Dim sym As Long
4490     For sym = 0 To 143
4491         zlibLens(sym) = 8
    Next sym
4493     For sym = 144 To 255
4494         zlibLens(sym) = 9
    Next sym
4496     For sym = 256 To 279
4497         zlibLens(sym) = 7
    Next sym
4499     For sym = 280 To 287
4500         zlibLens(sym) = 8
    Next sym
4502     ZlibBuild zlibLenCount, zlibLenSym, 0, 288
4503     For sym = 0 To 29
4504         zlibLens(sym) = 5
    Next sym
4506     ZlibBuild zlibDistCount, zlibDistSym, 0, 30
4507     ZlibCodes
End Sub

Private Sub ZlibDynamic()
    Dim nlen As Long, ndist As Long, ncode As Long, idx As Long, sym As Long, rep As Long, prev As Long, slack As Long, order As Variant
4512     order = Array(16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)
4513     nlen = ZlibBits(5) + 257
4514     ndist = ZlibBits(5) + 1
4515     ncode = ZlibBits(4) + 4
4516     If nlen > 286 Or ndist > 30 Then Err.Raise 5, , "inflate: too many codes"
4517     For idx = 0 To 18
4518         zlibLens(idx) = 0
    Next idx
4520     For idx = 0 To ncode - 1
4521         zlibLens(CLng(order(idx))) = ZlibBits(3)
    Next idx
4523     If ZlibBuild(zlibLenCount, zlibLenSym, 0, 19) <> 0 Then Err.Raise 5, , "inflate: incomplete code-length code"
4524     idx = 0
4525     Do While idx < nlen + ndist
4526         sym = ZlibDecode(zlibLenCount, zlibLenSym)
4527         If sym < 16 Then
4528             zlibLens(idx) = sym
4529             idx = idx + 1
        Else
4531             prev = 0
4532             If sym = 16 Then
4533                 If idx = 0 Then Err.Raise 5, , "inflate: repeat with no previous length"
4534                 prev = zlibLens(idx - 1)
4535                 rep = 3 + ZlibBits(2)
            ElseIf sym = 17 Then
4537                 rep = 3 + ZlibBits(3)
            Else
4539                 rep = 11 + ZlibBits(7)
            End If
4541             If idx + rep > nlen + ndist Then Err.Raise 5, , "inflate: too many lengths"
4542             Do While rep > 0
4543                 zlibLens(idx) = prev
4544                 idx = idx + 1
4545                 rep = rep - 1
            Loop
        End If
    Loop
4549     If zlibLens(256) = 0 Then Err.Raise 5, , "inflate: no end-of-block code"
4550     slack = ZlibBuild(zlibLenCount, zlibLenSym, 0, nlen)
4551     If slack <> 0 And nlen <> zlibLenCount(0) + zlibLenCount(1) Then Err.Raise 5, , "inflate: incomplete literal code"
4552     slack = ZlibBuild(zlibDistCount, zlibDistSym, nlen, ndist)
4553     If slack <> 0 And ndist <> zlibDistCount(0) + zlibDistCount(1) Then Err.Raise 5, , "inflate: incomplete distance code"
4554     ZlibCodes
End Sub

Private Sub ZlibInflate(ByVal first As Long, ByVal last As Long, ByVal limit As Long)
    ' Raw deflate from zlibIn(first .. last) into zlibOut(0 .. zlibOutLen - 1); raises on bad data or more than limit bytes out.
    Dim finalBlock As Long, kind As Long
4560     zlibPos = first
4561     zlibEnd = last
4562     zlibBitBuf = 0
4563     zlibBitCnt = 0
4564     zlibOutLen = 0
4565     zlibLimit = limit
4566     ReDim zlibOut(0 To 4095)
4567     Do
4568         finalBlock = ZlibBits(1)
4569         kind = ZlibBits(2)
4570         Select Case kind
            Case 0
4572                 ZlibStored
            Case 1
4574                 ZlibFixed
            Case 2
4576                 ZlibDynamic
            Case Else
4578                 Err.Raise 5, , "inflate: bad block type"
        End Select
    Loop While finalBlock = 0
End Sub

Private Function ZlibAdlerMatches(ByVal at As Long) As Boolean
    ' True when the Adler-32 of zlibOut equals the four big-endian bytes at zlibIn(at ...).
    Dim a As Long, b As Long, i As Long
4586     a = 1
4587     b = 0
4588     For i = 0 To zlibOutLen - 1
4589         a = (a + zlibOut(i)) Mod 65521
4590         b = (b + a) Mod 65521
    Next i
4592     ZlibAdlerMatches = (b = CLng(zlibIn(at)) * 256& + CLng(zlibIn(at + 1))) And (a = CLng(zlibIn(at + 2)) * 256& + CLng(zlibIn(at + 3)))
End Function

Private Function PdfTrimEnd(ByVal text As String) As String
    Dim n As Long, code As Long
4597     n = Len(text)
4598     Do While n > 0
4599         code = AscW(Mid$(text, n, 1))
4600         If code > 32 And code <> 133 And code <> 160 Then Exit Do
4601         n = n - 1
    Loop
4603     PdfTrimEnd = Left$(text, n)
End Function

Private Function PdfNamesDecoded(ByVal dict As String) As String
    ' The dictionary with every #xx escape inside a name replaced by its character (a name may hide a word behind #xx).
    Dim names As Object, hexes As Object, m As Object, h As Object, tokenText As String, result As String, at As Long
4609     Set names = CreateObject("VBScript.RegExp")
4610     names.Global = True
4611     names.Pattern = "/[^\x00\t\n\f\r ()<>\[\]{}/%]*"
4612     Set hexes = CreateObject("VBScript.RegExp")
4613     hexes.Global = True
4614     hexes.Pattern = "#([0-9A-Fa-f]{2})"
4615     at = 1
4616     For Each m In names.Execute(dict)
4617         result = result & Mid$(dict, at, m.FirstIndex + 1 - at)
4618         tokenText = CStr(m.Value)
4619         For Each h In hexes.Execute(m.Value)
4620             tokenText = Replace(tokenText, CStr(h.Value), ChrW(CLng("&H" & CStr(h.SubMatches(0)))))
        Next h
4622         result = result & tokenText
4623         at = m.FirstIndex + m.Length + 1
    Next m
4625     PdfNamesDecoded = result & Mid$(dict, at)
End Function

Private Function PdfDecode(ByVal path As String, ByVal outputBase As String) As Boolean
    ' The PDF decode step, done in VBA (2026.12.02.1: no PowerShell): every stream's dictionary is read strictly (a name written with #xx, a missing or
    ' wrong /Length, a filter other than a single /FlateDecode, a predictor, a bad zlib header, data that does not inflate to its Adler-32 or is over
    ' 4 MB all fail closed), the FlateDecode streams are inflated and written to outputBase (content) and outputBase.metadata (/Type /Metadata), each
    ' followed by a newline, and outputBase.status says ok or held:unreadable. True only when it said ok.
    Dim text As String, bytes() As Byte, streams As Object, m As Object, prefix As String, dict As String, i As Long, depth As Long, pair As String
    Dim rxLength As Object, rxFilter As Object, rxFlate As Object, rxPredictor As Object, rxMeta As Object, rxName As Object, found As Object
    Dim start As Long, size As Long, endAt As Long, tail As String, cmf As Long, flg As Long, total As Long, started As Double, elapsed As Double
    Dim sink As Object, metaSink As Object, target As Object, newline(0 To 0) As Byte, channel As Integer, source As Long
4637     On Error GoTo Held
4638     started = Timer
4639     source = FreeFile
4640     Open path For Binary Access Read As #source
4641     ReDim bytes(0 To LOF(source) - 1)
4642     Get #source, 1, bytes
4643     Close #source
4644     source = 0
4645     text = ReadLatin1(path, 2147483647)
4646     Set sink = CreateObject("ADODB.Stream")
4647     sink.Type = 1
4648     sink.Open
4649     Set metaSink = CreateObject("ADODB.Stream")
4650     metaSink.Type = 1
4651     metaSink.Open
4652     newline(0) = 10
4653     zlibIn = bytes
4654     Set streams = CreateObject("VBScript.RegExp")
4655     streams.Global = True
4656     streams.Pattern = "\bstream(?:\r\n|\r|\n)"
4657     Set rxLength = CreateObject("VBScript.RegExp")
4658     rxLength.Pattern = "/Length\s+(\d+)\b(?!\s+\d+\s+R)"
4659     Set rxFilter = CreateObject("VBScript.RegExp")
4660     rxFilter.Pattern = "/Filter\b"
4661     Set rxFlate = CreateObject("VBScript.RegExp")
4662     rxFlate.Pattern = "/Filter\s*/FlateDecode\b"
4663     Set rxPredictor = CreateObject("VBScript.RegExp")
4664     rxPredictor.Pattern = "/Predictor\s+(\d+)"
4665     Set rxMeta = CreateObject("VBScript.RegExp")
4666     rxMeta.Pattern = "/Type\s*/Metadata\b"
4667     Set rxName = CreateObject("VBScript.RegExp")
4668     rxName.Pattern = "/[^\x00\t\n\f\r ()<>\[\]{}/%]*#"
4669     For Each m In streams.Execute(text)
4670         elapsed = Timer - started
4671         If elapsed < 0 Then elapsed = elapsed + 86400#
4672         If elapsed > 60 Then
4673             scanHelperStatus = "timeout"
4674             GoTo Held
        End If
4676         prefix = PdfTrimEnd(Left$(text, m.FirstIndex))
4677         If Right$(prefix, 2) <> ">>" Then GoTo Held
4678         depth = 1
4679         i = Len(prefix) - 2
4680         Do While i > 0 And depth > 0
4681             i = i - 1
4682             pair = Mid$(prefix, IIf(i - 1 > 0, i - 1, 0) + 1, 2)
4683             If pair = ">>" Then
4684                 depth = depth + 1
4685                 i = i - 1
            ElseIf pair = "<<" Then
4687                 depth = depth - 1
4688                 i = i - 1
            End If
        Loop
4691         If depth <> 0 Then GoTo Held
4692         dict = PdfNamesDecoded(Mid$(prefix, i + 1))
4693         If rxName.Test(dict) Then GoTo Held
4694         Set found = rxLength.Execute(dict)
4695         If found.Count = 0 Then GoTo Held
4696         start = m.FirstIndex + m.Length
4697         size = CLng(found(0).SubMatches(0))
4698         endAt = InStr(start + 1, text, "endstream") - 1
4699         If endAt < start + size Then GoTo Held
4700         tail = Mid$(text, start + size + 1, endAt - start - size)
4701         If tail <> "" And tail <> vbCr And tail <> vbLf And tail <> vbCrLf Then GoTo Held
4702         If rxFilter.Test(dict) Then
4703             If Not rxFlate.Test(dict) Then GoTo Held
4704             Set found = rxPredictor.Execute(dict)
4705             If found.Count > 0 Then
4706                 If CLng(found(0).SubMatches(0)) >= 2 Then GoTo Held
            End If
4708             If size < 8 Then GoTo Held
4709             cmf = bytes(start)
4710             flg = bytes(start + 1)
4711             If (cmf And 15) <> 8 Or (cmf \ 16) > 7 Or ((cmf * 256& + flg) Mod 31) <> 0 Or (flg And 32) <> 0 Then GoTo Held
4712             ZlibInflate start + 2, start + size - 5, 4194304
4713             If Not ZlibAdlerMatches(start + size - 4) Then GoTo Held
4714             total = total + zlibOutLen + 1
4715             If total > 4194304 Then GoTo Held
4716             Set target = sink
4717             If rxMeta.Test(dict) Then Set target = metaSink
4718             If zlibOutLen > 0 Then
4719                 ReDim Preserve zlibOut(0 To zlibOutLen - 1)
4720                 target.Write zlibOut
            End If
4722             target.Write newline
        End If
    Next m
4725     sink.SaveToFile outputBase, 2
4726     metaSink.SaveToFile outputBase & ".metadata", 2
4727     sink.Close
4728     metaSink.Close
4729     channel = FreeFile
4730     Open outputBase & ".status" For Output As #channel
4731     Print #channel, "ok"
4732     Close #channel
4733     PdfDecode = True
4734     Exit Function
Held:
4736     On Error Resume Next
4737     If source <> 0 Then Close #source
4738     sink.Close
4739     metaSink.Close
4740     channel = FreeFile
4741     Open outputBase & ".status" For Output As #channel
4742     Print #channel, "held:unreadable"
4743     Close #channel
4744     Err.Clear
4745     PdfDecode = False
End Function

Private Function PdfStreams(ByVal path As String, ByVal data As String) As String
    Dim fs As Object, tempDir As String, scanFile As String
    Dim decoded As String, cleaned As String, notes As String, kind As String, unsafe As Boolean, where As String, label As Variant, scanPass As Long, scanPath As String
    Dim failureNumber As Long, failureText As String
4752     On Error GoTo Failed
4753     scanTried = True
4754     pdfPhase = "decode helper"
4755     Set fs = CreateObject("Scripting.FileSystemObject")
4756     tempDir = fs.BuildPath(fs.GetSpecialFolder(2), "FixtureScan-" & fs.GetTempName)
4757     If Len(currentFolder) > 0 Then
4758         If LCase$(Left$(fs.GetAbsolutePathName(tempDir), Len(fs.GetAbsolutePathName(currentFolder)) + 1)) = LCase$(fs.GetAbsolutePathName(currentFolder) & "\") Then Err.Raise 5, , "scan temp must be outside the output folder"
    End If
4760     fs.CreateFolder tempDir
4761     scanTempDir = tempDir
4762     scanFile = fs.BuildPath(tempDir, "FixtureScan-decoded.bin")
    ' The decode is done by PdfDecode, in this macro (no helper program is started). A timeout (60 s) or any stream it cannot read holds the file.
4764     If Not PdfDecode(path, scanFile) Then
4765         If scanHelperStatus = "timeout" Then AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper timeout"
4766         GoTo Held
    End If
4768     If Not fs.FileExists(scanFile & ".status") Then GoTo Held
4769     If Trim$(ReadLatin1(scanFile & ".status", 256)) <> "ok" Then GoTo Held
4770     scanHelperStatus = "ok"
4771     For scanPass = 0 To 1
4772         scanPath = scanFile
4773         where = "inside a content stream"
4774         If scanPass = 1 Then
4775             scanPath = scanFile & ".metadata"
4776             where = "in compressed metadata"
        End If
4778         decoded = ReadLatin1(scanPath, 4194304)
4779         pdfSpotScope = "in the decoded " & IIf(scanPass = 1, "metadata", "content streams")
4780         notes = PdfPlan(decoded, cleaned, unsafe)
4781         pdfSpotScope = ""
4782         pdfPhase = "decode helper"
4783         kind = PdfKind(decoded)
4784         If Len(notes) > 0 Or Len(kind) > 0 Then
4785             If Len(kind) = 0 Then
4786                 For Each label In Array("user name", "profile folder", "computer name", "domain", "logon server")
4787                     If InStr(notes, CStr(label)) > 0 Then kind = kind & IIf(Len(kind) > 0, " / ", "") & CStr(label)
                Next label
4789                 If Len(kind) = 0 Then kind = PdfKind(data)
4790                 If Len(kind) = 0 Then kind = "an unknown name kind"
            End If
4792             If Len(PdfStreams) > 0 Then PdfStreams = PdfStreams & "; "
4793             If Len(notes) > 0 Then
4794                 For Each label In Split(notes, "; ")
4795                     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(label) & "; stream /FlateDecode; decode helper ok"
                Next label
4797                 PdfStreams = PdfStreams & notes
            Else
4799                 PdfStreams = PdfStreams & where & " held " & kind
4800                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & where & " held " & kind & "; stream /FlateDecode; decode helper ok"
            End If
        End If
    Next scanPass
ScanCleanup:
4805     On Error Resume Next
4806     Set fs = CreateObject("Scripting.FileSystemObject")
4807     If Len(tempDir) > 0 Then
4808         ScanTempRemove tempDir
    End If
4810     If Err.Number <> 0 Then
4811         PdfStreams = "a compressed part it could not read held an unknown name kind"
4812         Err.Clear
    Else
4814         scanTempDir = ""
    End If
4816     On Error GoTo 0
4817     If failureNumber <> 0 Then Err.Raise failureNumber, "PdfStreams", failureText
4818     Exit Function
Held:
4820     If scanHelperStatus <> "timeout" Then scanHelperStatus = "held:unreadable"
4821     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper " & scanHelperStatus
4822     PdfStreams = "a compressed part it could not read held an unknown name kind"
4823     GoTo ScanCleanup
Failed:
4825     failureNumber = Err.Number: failureText = Err.Description
4826     Resume ScanCleanup
End Function

Private Function PdfGuard(ByVal path As String) As String
    Dim data As String, cleaned As String, again As String, notes As String, remaining As String, unsafe As Boolean, hit As Variant
    Dim failureNumber As Long, failureLine As Long, failureText As String
4832     stepLabel = currentIdentity & ": pdf privacy check"
4833     scanHelperStatus = "not run"
4834     scanTried = False
4835     pdfPhase = "read"
4836     pdfSpots = ""
4837     pdfSpotScope = ""
4838     pdfFailure = ""
4839     On Error GoTo Failed
4840     data = ReadLatin1(path, 4194304)
4841     pdfPhase = "check"
4842     notes = PdfPlan(data, cleaned, unsafe)
4843     remaining = PdfStreams(path, data)
4844     PdfLogSpots
4845     If Len(pdfFailure) > 0 Then AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf check stopped: " & pdfFailure & "; decode helper " & scanHelperStatus
4846     If Len(remaining) > 0 Then
4847         If Len(notes) > 0 Then
4848             For Each hit In Split(notes, "; ")
4849                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
            Next hit
4851             remaining = notes & "; " & remaining
        End If
4853         PdfGuard = remaining
4854         Exit Function
    End If
4856     If Len(notes) = 0 Then Exit Function
4857     For Each hit In Split(notes, "; ")
4858         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
    Next hit
4860     If unsafe Then
4861         PdfGuard = notes
4862         Exit Function
    End If
4864     pdfPhase = "write"
4865     PdfWrite path, cleaned
4866     data = ReadLatin1(path, 4194304)
4867     If data <> cleaned Then PdfGuard = notes & "; write/read verification failed": Exit Function
4868     remaining = PdfStreams(path, data)
4869     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = remaining: Exit Function
4870     pdfPhase = "re-check"
4871     remaining = PdfPlan(data, again, unsafe)
4872     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = notes & "; re-check found a hit": Exit Function
4873     For Each hit In Split(notes, "; ")
4874         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; replaced in place, re-checked clean"
    Next hit
4876     RecordMitigation "pdf-metadata-scrubbed", False, True
4877     Exit Function
Failed:
    ' The check stopped on an error. It says where (the step, the error number and the line), never a name; an unexplained hit stays held, and the decode helper
    ' still runs if it has not (an error before it must not leave a compressed part unread).
4881     failureLine = Erl
4882     failureNumber = Err.Number
4883     failureText = CleanError(Err.Description)
4884     Err.Clear
4885     If Len(notes) = 0 Then notes = "elsewhere held an unknown name kind"
4886     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at the check itself, which stopped in the " & pdfPhase & " step with error " & CStr(failureNumber) & " at line " & CStr(failureLine) & " (" & failureText & "); decode helper " & scanHelperStatus
4887     If Not scanTried And Len(data) > 0 Then
4888         On Error Resume Next
4889         remaining = PdfStreams(path, data)
4890         Err.Clear
4891         On Error GoTo 0
4892         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf decode helper run after the stop: " & scanHelperStatus
4893         If Len(remaining) > 0 Then notes = notes & "; " & remaining
    End If
4895     PdfLogSpots
4896     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & notes & "; decode helper " & scanHelperStatus
4897     PdfGuard = notes & "; could not be checked or scrubbed"
End Function

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
4903     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
    BudgetCheck
4906     value = CStr(doc.SummaryInfo(field))
4907     If Err.Number <> 0 Then
4908         Err.Clear
4909         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
4911         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
4913         result = NEUTRAL_VALUE
    Else
4915         result = "set by SolidWorks (redacted)"
    End If
4917     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
4922     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
4928     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
4933     For field = 2 To 5
4934         status = SummaryStatus(field)
4935         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
4941     labels = Array("author", "keywords", "comment", "savedby")
4942     For field = 2 To 5
4943         status = rbStatus(field)
4944         If Len(status) = 0 Then status = "not read"
4945         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
4947     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
4953     If launched Then
4954         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
4956         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
4958         note = "user name notice: shown, answer OK"
    End If
4960     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
4965     Set stream = CreateObject("ADODB.Stream")
4966     stream.Type = 2
4967     stream.Charset = charset
4968     stream.Open
4969     stream.LoadFromFile path
4970     text = stream.ReadText
4971     stream.Close
4972     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
4978     Set stream = CreateObject("ADODB.Stream")
4979     stream.Type = 2
4980     stream.Charset = "utf-8"
4981     stream.Open
4982     stream.WriteText text
4983     stream.Position = 0
4984     stream.Type = 1
4985     stream.Position = 3
4986     again = stream.Read
4987     stream.Close
4988     same = (UBound(again) = UBound(bytes))
4989     If same Then
4990         For i = 0 To UBound(bytes)
4991             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
4994     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
5002     Set stream = CreateObject("ADODB.Stream")
5003     stream.Type = 1
5004     stream.Open
5005     stream.LoadFromFile path
5006     size = stream.Size
5007     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
5008     If size = 0 Then
5009         stream.Close
5010         sweepEncoding = "utf-8"
5011         SweepRead = ""
5012         Exit Function
    End If
5014     bytes = stream.Read
5015     stream.Close
5016     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
5017         sweepEncoding = "utf-16-le-bom"
5018         SweepRead = SweepText(path, "unicode")
5019         Exit Function
    End If
5021     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
5022         sweepEncoding = "utf-16-be-bom"
5023         SweepRead = SweepText(path, "unicodeFFFE")
5024         Exit Function
    End If
5026     If size >= 3 Then
5027         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
5028             sweepEncoding = "utf-8-bom"
5029             SweepRead = SweepText(path, "utf-8")
5030             Exit Function
        End If
    End If
5033     For i = 0 To UBound(bytes)
5034         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
5036     text = SweepText(path, "utf-8")
5037     If SweepReencodes(text, bytes) Then
5038         sweepEncoding = "utf-8"
5039         SweepRead = text
5040         Exit Function
    End If
5042     sweepEncoding = "ansi"
5043     channel = FreeFile
5044     Open path For Binary Access Read As #channel
5045     text = Space$(LOF(channel))
5046     Get #channel, , text
5047     Close #channel
5048     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
5054     Select Case sweepEncoding
        Case "utf-8"
5056             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
5058             Set stream = CreateObject("ADODB.Stream")
5059             stream.Type = 2
5060             If sweepEncoding = "utf-16-le-bom" Then
5061                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
5063                 stream.Charset = "unicodeFFFE"
            Else
5065                 stream.Charset = "utf-8"
            End If
5067             stream.Open
5068             stream.WriteText text
5069             stream.SaveToFile path, 2
5070             stream.Close
        Case Else
5072             Set fs = CreateObject("Scripting.FileSystemObject")
5073             If fs.FileExists(path) Then fs.DeleteFile path, True
5074             channel = FreeFile
5075             Open path For Binary Access Write As #channel
5076             Put #channel, , text
5077             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
5084     Set stream = CreateObject("ADODB.Stream")
5085     stream.Type = 2
5086     stream.Charset = "iso-8859-1"
5087     stream.Open
5088     stream.LoadFromFile path
5089     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
5090     text = stream.ReadText
5091     stream.Close
5092     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
5098     Set stream = CreateObject("ADODB.Stream")
5099     stream.Type = 2
5100     stream.Charset = charset
5101     stream.Open
5102     stream.WriteText text
5103     stream.Position = 0
5104     stream.Type = 1
5105     If charset = "utf-8" Then skip = 3
5106     If charset = "unicode" Then skip = 2
5107     stream.Position = skip
5108     If stream.Size > skip Then
5109         bytes = stream.Read
5110         For i = 0 To UBound(bytes)
5111             result = result & ChrW(bytes(i))
        Next i
    End If
5114     stream.Close
5115     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
5121     ok = True
5122     For i = 1 To Len(text)
5123         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
5125     If ok Then
5126         For i = 1 To Len(text)
5127             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
5130     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
5136     For code = 65 To 90
5137         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
5139     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
5147     unit = 1
5148     If wide Then unit = 2
5149     If Len(needle) > 0 Then
5150         pos = InStr(1, data, needle, vbBinaryCompare)
5151         Do While pos > 0 And Not found
5152             before = ""
5153             after = ""
5154             If pos > unit Then before = Mid$(data, pos - unit, 1)
5155             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
5156             If word Then
5157                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
5159                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
5161             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
5164     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
5172     data = AsciiLower(ReadLatin1(path, 4194304))
5173     words(0) = EnvText("USERNAME")
5174     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
5175     words(2) = EnvText("COMPUTERNAME")
5176     words(3) = EnvText("USERDOMAIN")
5177     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
5178     For k = 0 To 4
5179         word = words(k)
5180         If Len(word) > 0 Then
5181             isWord = NameInsideComponents(LCase$(word))
5182             forms(0) = word
5183             forms(1) = LCase$(word)
5184             forms(2) = UCase$(word)
5185             For f = 0 To 2
5186                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
5187                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
5188                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
5189                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
5191                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
5196     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
5201     For attempt = 1 To 3
5202         If Not done Then
5203             On Error Resume Next
5204             Err.Clear
5205             If fs.FileExists(path) Then fs.DeleteFile path, True
5206             done = (Err.Number = 0 And Not fs.FileExists(path))
5207             Err.Clear
5208             On Error GoTo 0
        End If
    Next attempt
5211     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
5216     For attempt = 1 To 3
5217         If Not done Then
5218             On Error Resume Next
5219             Err.Clear
5220             fs.CreateTextFile(path, True).Close
5221             done = (Err.Number = 0)
5222             Err.Clear
5223             On Error GoTo 0
        End If
    Next attempt
5226     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
5230     If Len(notes) > 0 Then notes = notes & " | "
5231     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
5240     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
5241     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
5242     why = "stray file, name found"
5243     On Error Resume Next
5244     hit = StrayHasNeedle(path)
5245     If Err.Number <> 0 Then
5246         hit = True
5247         why = "stray file, unreadable"
5248         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
5250     Err.Clear
5251     On Error GoTo 0
5252     If Not hit Then Exit Sub
5253     If SweepDelete(fs, path) Then
5254         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
5256         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
5258         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
5259         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
5267     fileName = fs.GetFileName(path)
5268     ext = LCase$(fs.GetExtensionName(path))
5269     If LCase$(Left$(fileName, 12)) = "fixturescan-" Then
5270         privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
5271         SweepNote notes, "zip refused: scan temp in output folder"
5272         Exit Sub
    End If
5274     If InStr(", " & privateStuck & ", ", ", " & fileName & ", ") > 0 Then Exit Sub
5275     If ext = "pdf" Then
5276         If Not nameHolds Is Nothing Then
5277             If nameHolds.Exists(fileName) Then
5278                 If Not namesAllowed Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
5279                 Exit Sub
            End If
        End If
    End If
5283     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
5284         If Not SweepDelete(fs, path) Then
5285             If SweepTruncate(fs, path) Then
5286                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
5288                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
5291         Exit Sub
    End If
5293     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
5294         SweepStray fs, path, fileName, ext, notes
5295         Exit Sub
    End If
5297     For attempt = 1 To 3
5298         If Not done Then
5299             On Error Resume Next
5300             Err.Clear
5301             text = SweepRead(path)
5302             If Err.Number = 0 Then
5303                 cleaned = PrivacyScrub(text)
5304                 If cleaned <> text Then SweepWrite path, cleaned
            End If
5306             done = (Err.Number = 0)
5307             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
5308             Err.Clear
5309             On Error GoTo 0
        End If
    Next attempt
5312     If done Then Exit Sub
5313     reason = "unreadable"
5314     If capped Then reason = "too large to check (over 4 MB)"
5315     sweepEmptiedCount = sweepEmptiedCount + 1
5316     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
5317     sweepEmptied = sweepEmptied & fileName
5318     If SweepTruncate(fs, path) Then
5319         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
5321         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
5323         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
5324         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
5330     sweepListFailed = True
5331     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
5332     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
5337     On Error Resume Next
5338     Err.Clear
5339     Set here = fs.GetFolder(dirPath)
5340     If Err.Number = 0 Then Set children = here.Files
5341     If Err.Number = 0 Then
5342         For Each item In children
5343             list = list & item.Path & vbLf
        Next item
    End If
5346     If Err.Number <> 0 Then SweepListFailure dirPath, notes
5347     entries = Split(list, vbLf)
5348     For i = 0 To UBound(entries)
5349         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
5351     list = ""
5352     If Not here Is Nothing Then Set children = here.SubFolders
5353     If Err.Number = 0 And Not here Is Nothing Then
5354         For Each item In children
5355             list = list & item.Path & vbLf
        Next item
    End If
5358     If Err.Number <> 0 Then SweepListFailure dirPath, notes
5359     entries = Split(list, vbLf)
5360     For i = 0 To UBound(entries)
5361         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
5368     Set fs = CreateObject("Scripting.FileSystemObject")
5369     SweepFolder fs, folder, notes
5370     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
5371     If sweepAnsiSkipped Then
5372         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
5373         sweepAnsiSkipped = False
    End If
5375     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5384     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5387     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5390     doc.SummaryInfo(4) = ""
5391     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5394     doc.SummaryInfo(5) = NEUTRAL_VALUE
5395     Err.Clear
5396     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
    BudgetCheck
5399     Set manager = doc.Extension.CustomPropertyManager("")
5400     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
    BudgetCheck
5403         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
    BudgetCheck
5406         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
    BudgetCheck
5410     configs = doc.GetConfigurationNames()
5411     If Not IsEmpty(configs) Then
5412         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
    BudgetCheck
5415             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
5416             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
    BudgetCheck
5419                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
    BudgetCheck
5422                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
5430     text = Replace(text, "\", "\\")
5431     text = Replace(text, Chr$(34), "\" & Chr$(34))
5432     text = Replace(text, vbCr, "\r")
5433     text = Replace(text, vbLf, "\n")
5434     text = Replace(text, vbTab, "\t")
5435     For code = 0 To 31
5436         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
5438     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
5443     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
5444     Set regex = CreateObject("VBScript.RegExp")
5445     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
5449     text = PrivacyScrub(text)
5450     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
5451     text = regex.Replace(text, "<path>")
5452     regex.Pattern = "\\\\[^\s""']+"
5453     text = regex.Replace(text, "<path>")
5454     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
5455     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
5460     Set stream = CreateObject("ADODB.Stream")
5461     stream.Type = 2
5462     stream.Charset = "utf-8"
5463     stream.Open
5464     stream.WriteText text
5465     stream.Position = 0
5466     stream.Type = 1
5467     stream.Position = 3
5468     Set binaryStream = CreateObject("ADODB.Stream")
5469     binaryStream.Type = 1
5470     binaryStream.Open
5471     stream.CopyTo binaryStream
5472     binaryStream.SaveToFile path, 2
5473     binaryStream.Close
5474     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
5480     If Not replayingPicks Then RememberPick entity, appendSelection, mark
5481     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
    BudgetCheck
5484     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
    BudgetCheck
5487     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
    BudgetCheck
5491     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
    BudgetCheck
5494     If TypeOf entity Is SldWorks.SketchSegment Then
5495         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
5498         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
5500         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
    BudgetCheck
5505         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
5506         selected = TryTopologySelect(topology, appendSelection, data)
5507         afterSelect = before
5508         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
    BudgetCheck
5511             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
5512             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
5513             If Select4Grew(appendSelection, before, afterSelect) Then
5514                 RecordMitigation "select4-false-but-selected", True
5515                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
5516                 selected = True
            End If
        End If
5519         If Not selected Then
5520             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
    BudgetCheck
5523             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
5524                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
5526             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
5533     If Not appendSelection Then pickCount = 0
5534     If pickCount < 0 Then Exit Sub
5535     If pickCount > 3 Then
5536         pickCount = -1
5537         Exit Sub
    End If
5539     Set pickEntities(pickCount) = entity
5540     pickAppends(pickCount) = appendSelection
5541     pickMarks(pickCount) = mark
5542     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
5548     If appendSelection Then
5549         Select4Grew = (after = before + 1)
    Else
5551         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
5560     If Not appendSelection Then Exit Function
5561     RecordMitigation "multiselect2-append-count", True
5562     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
5563     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
5564     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
5565     If after <> before + 1 Then Exit Function
5566     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
5567     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
5573     If Not IsArray(matrix) Then Exit Function
5574     first = LBound(matrix)
5575     If UBound(matrix) - first < 12 Then Exit Function
5576     For i = 0 To 12
5577         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
5579     For i = 0 To 2
5580         For j = 0 To 2
5581             dot = 0#
5582             For k = 0 To 2
5583                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
5585             expected = 0#
5586             If i = j Then expected = 1#
5587             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
5590     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
5596     first = LBound(matrix)
5597     scaleFactor = CDbl(matrix(first + 12))
5598     For j = 0 To 2
5599         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
5601     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
5606     For i = LBound(values) To UBound(values)
5607         If i > LBound(values) Then text = text & ","
5608         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
5610     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
5614     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
    BudgetCheck
5625     matrix = view.ModelToViewTransform.ArrayData
5626     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
5627     first = LBound(matrix)
5628     For i = 0 To 5
5629         ones = 0
5630         zeros = 0
5631         For j = 0 To 2
5632             If i < 3 Then
5633                 value = CDbl(matrix(first + 3 * i + j))
            Else
5635                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
5637             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
5638             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
5640         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
5642     For i = 0 To 2
5643         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
5650     first = LBound(matrix)
5651     For j = 0 To 2
5652         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
5654     For i = 0 To 2
5655         For j = 0 To 2
5656             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
5659     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
5665     first = LBound(matrix)
5666     For i = 0 To 2
5667         For j = 0 To 2
5668             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
5671     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
5675     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
5683     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
5688     For i = 0 To 2
5689         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
5691     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
5697     stored = record(key)
5698     If convert = 0 Then
5699         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
5701         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
5708     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
    BudgetCheck
5711         Set curve = entity.GetCurve()
5712         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
    BudgetCheck
5715             If curve.IsLine() Then
5716                 Set record = CreateObject("Scripting.Dictionary")
5717                 record("kind") = "line"
5718                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
    BudgetCheck
5721                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
    BudgetCheck
5724                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
    BudgetCheck
5727                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
    BudgetCheck
5731                 parameters = curve.CircleParams
5732                 Set record = CreateObject("Scripting.Dictionary")
5733                 record("kind") = "circle"
5734                 Set record("entity") = entity
5735                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
5737                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
5738                 record("radius") = CDbl(parameters(6))
5739                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
    BudgetCheck
5742                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function TransformPoint(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' A point through IMathTransform.ArrayData (row-vector convention): (p x R) * scale + translation.
5750     TransformPoint = MatrixPoint(matrix, CDbl(point(0)), CDbl(point(1)), CDbl(point(2)))
End Function

Private Function TransformDirection(ByVal matrix As Variant, ByVal v As Variant) As Variant
    ' A direction (a circle's axis) through the rotation only.
    Dim first As Long, j As Long, result(2) As Double
5756     first = LBound(matrix)
5757     For j = 0 To 2
5758         result(j) = CDbl(v(0)) * CDbl(matrix(first + j)) + CDbl(v(1)) * CDbl(matrix(first + 3 + j)) + CDbl(v(2)) * CDbl(matrix(first + 6 + j))
    Next j
5760     TransformDirection = Array(result(0), result(1), result(2))
End Function

Private Function TransformIsIdentity(ByVal matrix As Variant) As Boolean
    Dim first As Long, i As Long, expected As Double
5765     first = LBound(matrix)
5766     For i = 0 To 12
5767         expected = 0#
5768         If i = 0 Or i = 4 Or i = 8 Or i = 12 Then expected = 1#
5769         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then Exit Function
    Next i
5771     TransformIsIdentity = True
End Function

Private Function TransformText(ByVal matrix As Variant) As String
    ' The translation in mm (and a note when the transform also turns or scales): the frame an edge list was read in, as logged.
    Dim first As Long, i As Long, expected As Double, turned As Boolean
5777     first = LBound(matrix)
5778     For i = 0 To 8
5779         expected = 0#
5780         If i = 0 Or i = 4 Or i = 8 Then expected = 1#
5781         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then turned = True
    Next i
5783     If Abs(CDbl(matrix(first + 12)) - 1#) > 0.000000001 Then turned = True
5784     TransformText = "(" & NumberList(Array(Round(CDbl(matrix(first + 9)) * 1000#, 6), Round(CDbl(matrix(first + 10)) * 1000#, 6), Round(CDbl(matrix(first + 11)) * 1000#, 6))) & ") mm" & IIf(turned, ", rotated or scaled", "")
End Function

Private Function ComponentTransform(ByVal component As Object) As Variant
    ' The component's real transform (IComponent2.Transform2, else GetTotalTransform(True)) as ArrayData, or Empty when neither reads or it is not a rotation.
    Dim data As Variant
5790     On Error Resume Next
    stepLabel = currentIdentity & ": ComponentTransform ArrayData"
    BudgetCheck
5793     data = component.Transform2.ArrayData
5794     If Err.Number <> 0 Or Not IsArray(data) Then
5795         Err.Clear
5796         data = Empty
    stepLabel = currentIdentity & ": ComponentTransform GetTotalTransform"
    BudgetCheck
5799         data = component.GetTotalTransform(True).ArrayData
    End If
5801     If Err.Number <> 0 Then
5802         Err.Clear
5803         data = Empty
    End If
5805     On Error GoTo 0
5806     If Not IsArray(data) Then Exit Function
5807     If Not MatrixUsable(data) Then Exit Function
5808     ComponentTransform = data
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal matrix As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once taken through `matrix`?
    Dim record As Object
5814     For Each record In mine
5815         If Not InsideBox(TransformPoint(matrix, record("p0")), box(1), box(2)) Then Exit Function
5816         If record("kind") = "line" Then
5817             If Not InsideBox(TransformPoint(matrix, record("p1")), box(1), box(2)) Then Exit Function
        End If
    Next record
5820     ComponentFits = True
End Function

Private Sub AddSilhouetteRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The straight silhouette edges (the side outline of a cylinder seen across its axis is one, not a model edge) of the entities
    ' IView.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge) answers, as line records marked silhouette. These are ISilhouetteEdge, not IEdge:
    ' GetCurve, GetStartPoint and GetEndPoint (an IMathPoint, read through ArrayData), and no vertices. An entity that cannot be read is counted and logged once.
    Dim entity As Variant, curve As Object, record As Object, isLine As Boolean, p0 As Variant, p1 As Variant, unreadable As Long, lastError As Long
5828     For Each entity In raw
5829         isLine = False
5830         On Error Resume Next
    stepLabel = currentIdentity & ": AddSilhouetteRecords GetCurve"
    BudgetCheck
5833         Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": AddSilhouetteRecords IsLine"
    BudgetCheck
5836         If Not curve Is Nothing Then isLine = curve.IsLine()
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
    BudgetCheck
5839         p0 = entity.GetStartPoint().ArrayData
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
    BudgetCheck
5842         p1 = entity.GetEndPoint().ArrayData
5843         If Err.Number <> 0 Then
5844             unreadable = unreadable + 1
5845             lastError = Err.Number
5846             isLine = False
        End If
5848         Err.Clear
5849         On Error GoTo 0
5850         If isLine Then
5851             Set record = CreateObject("Scripting.Dictionary")
5852             record("kind") = "line"
5853             Set record("entity") = entity
5854             record("p0") = Array(CDbl(p0(LBound(p0))), CDbl(p0(LBound(p0) + 1)), CDbl(p0(LBound(p0) + 2)))
5855             record("p1") = Array(CDbl(p1(LBound(p1))), CDbl(p1(LBound(p1) + 1)), CDbl(p1(LBound(p1) + 2)))
5856             record("silhouette") = True
    stepLabel = currentIdentity & ": AddSilhouetteRecords Add"
    BudgetCheck
5859             found.Add record
        End If
    Next entity
5862     If unreadable > 0 Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & CStr(unreadable) & " silhouette edge" & IIf(unreadable = 1, "", "s") & " could not be read (ISilhouetteEdge GetCurve, GetStartPoint or GetEndPoint raised error " & CStr(lastError) & ")"
End Sub

Private Function AssemblyOwnPrefix(ByVal prefix As String, ByVal own As String) As Boolean
    Dim tail As String, i As Long
5867     If Len(own) = 0 Then Exit Function
5868     If StrComp(prefix, own, vbTextCompare) = 0 Then AssemblyOwnPrefix = True: Exit Function
5869     If StrComp(Left$(prefix, Len(own) + 1), own & "-", vbTextCompare) <> 0 Then Exit Function
5870     tail = Mid$(prefix, Len(own) + 2)
5871     If Len(tail) = 0 Then Exit Function
5872     For i = 1 To Len(tail)
5873         If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Exit Function
    Next i
5875     AssemblyOwnPrefix = True
End Function

Private Sub AddAssemblyEdges(ByVal view As Object, ByVal components As Variant, ByVal found As Collection, ByVal assemblyName As String, Optional ByVal silhouettes As Boolean = False)
    ' The drawing view of an assembly (D19a): IView.GetVisibleEntities2 takes the component whose edges are wanted (Nothing gives a part's), so each component
    ' the view shows is asked in turn (IView.GetVisibleComponents). components(k) = Array(name, low, high, shift) in meters: the component's box in the assembly
    ' and where its own origin stands there. SolidWorks reports a component's edge points in the component's own (part) frame, so the component's real
    ' transform (Transform2, else GetTotalTransform; the plan's shift when neither reads) is tried first and the points taken as assembly coordinates only
    ' when it does not bring them into the box (mitigation drawing-assembly-edges-part-space when the transform was used); the frame used is logged with its
    ' translation in mm. When neither fits, the recipe fails naming the component. silhouettes: the straight silhouette edges are read too (records marked silhouette).
    Dim shown As Variant, component As Variant, label As String, k As Long, which As Long, raw As Variant, mine As Collection, record As Object, outlines As Collection, outline As Collection
    Dim one As Collection, real As Variant, planned As Variant, matrix As Variant, frameText As String, planSource As String, seen As String, viewName As String, moved As Boolean, box As Variant, size As Long, shownNames As String, shownCount As Long, rawOutlines As Variant, axis As Variant
    stepLabel = currentIdentity & ": AddAssemblyEdges GetName2"
    BudgetCheck
5889     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
    BudgetCheck
5892     shown = view.GetVisibleComponents()
5893     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
5895     For Each component In shown
5896         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
5899         shownNames = shownNames & CStr(component.Name2)
5900         shownCount = shownCount + 1
    Next component
5902     If Not silhouettes Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
5903     seen = ","
5904     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
5907         label = CStr(component.Name2)
5908         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
        ' Only a prefix that is exactly the assembly's own name is removed: a component under any other prefix (sub-1/pin-1) is not top-level and never matches.
5910         If InStr(label, "/") > 0 Then
5911             If AssemblyOwnPrefix(Left$(label, InStr(label, "/") - 1), assemblyName) And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)
        End If
5913         size = Len(label)
5914         Do While size > 0
5915             If Mid$(label, size, 1) Like "#" Then
5916                 size = size - 1
            Else
5918                 Exit Do
            End If
        Loop
5921         If size > 0 And size < Len(label) Then
5922             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
5924         which = -1
5925         For k = 0 To UBound(components)
5926             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
5928         If which >= 0 Then
5929             box = components(which)
5930             label = CStr(components(which)(0))
5931             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
    BudgetCheck
5934             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
5935             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
5936             Set mine = New Collection
5937             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
    BudgetCheck
5940             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
5941             real = ComponentTransform(component)
5942             planSource = "component transform "
5943             If IsArray(real) Then
5944                 planned = real
            Else
5946                 planSource = "planned placement "
5947                 planned = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, CDbl(box(3)(0)), CDbl(box(3)(1)), CDbl(box(3)(2)), 1#)
            End If
5949             moved = False
5950             matrix = Empty
5951             If Not TransformIsIdentity(planned) Then
5952                 If ComponentFits(mine, box, planned) Then
5953                     matrix = planned
5954                     moved = True
5955                     frameText = planSource & TransformText(planned)
                End If
            End If
5958             If Not IsArray(matrix) Then
5959                 matrix = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#)
5960                 frameText = "identity"
5961                 If Not TransformIsIdentity(planned) Then frameText = "identity (the " & planSource & TransformText(planned) & " did not bring the points into the box)"
5962                 If Not ComponentFits(mine, box, matrix) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
5964             If moved Then
5965                 RecordMitigation "drawing-assembly-edges-part-space", True, True
5966                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
5968             Set outlines = New Collection
5969             If silhouettes Then
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
    BudgetCheck
5972                 rawOutlines = view.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge)
5973                 If IsArray(rawOutlines) Then
5974                     Set outline = New Collection
5975                     AddSilhouetteRecords outline, rawOutlines
5976                     For Each record In outline
5977                         Set one = New Collection
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
5980                         one.Add record
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
5983                         If ComponentFits(one, box, matrix) Then outlines.Add record
                    Next record
                End If
            End If
5987             For Each record In outlines
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
5990                 mine.Add record
            Next record
5992             For Each record In mine
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
5995                 record("askedComponent") = CStr(component.Name2)
5996                 record("edgeCount") = UBound(raw) - LBound(raw) + 1
5997                 record("edgeFrame") = frameText
5998                 record("p0") = TransformPoint(matrix, record("p0"))
5999                 If record("kind") = "line" Then record("p1") = TransformPoint(matrix, record("p1"))
6000                 If record("kind") = "circle" Then
6001                     axis = TransformDirection(matrix, record("axis"))
6002                     record("axis") = axis
6003                     record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(axis(0)), CDbl(axis(1)), CDbl(axis(2)), CDbl(record("raw")(6)))
                End If
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
6007                 found.Add record
            Next record
        End If
    Next component
6011     For k = 0 To UBound(components)
6012         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingMissPoint(ByVal point As Variant) As String
6017     DrawingMissPoint = NumberList(Array(CDbl(point(0)) * 1000#, CDbl(point(1)) * 1000#, CDbl(point(2)) * 1000#))
End Function

Private Function DrawingMiss(ByVal view As Object, ByVal records As Collection, ByVal valueMm As Double) As String
    Dim record As Object, counts As Object, outlineTotal As Object, outlineSeen As Object, text As String, component As String, sampled As Long, isOutline As Boolean
6022     Set counts = CreateObject("Scripting.Dictionary")
6023     Set outlineTotal = CreateObject("Scripting.Dictionary")
6024     Set outlineSeen = CreateObject("Scripting.Dictionary")
6025     For Each record In records
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6028         If record.Exists("silhouette") Then
6029             component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6032             If Not outlineTotal.Exists(component) Then outlineTotal(component) = 0
6033             outlineTotal(component) = outlineTotal(component) + 1
        End If
    Next record
    stepLabel = currentIdentity & ": DrawingMiss GetName2"
    BudgetCheck
6038     text = "drawing: miss " & NumberList(Array(valueMm)) & ": " & view.GetName2()
6039     For Each record In records
6040         component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6043         isOutline = record.Exists("silhouette")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6046         If Not counts.Exists(component) Then
6047             counts(component) = 0
6048             text = text & "; (" & component & ") " & CStr(record("edgeCount")) & " edges, frame " & record("edgeFrame") & ": "
        End If
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6052         If isOutline And Not outlineSeen.Exists(component) Then
6053             outlineSeen(component) = 0
6054             text = text & "; " & CStr(outlineTotal(component)) & " silhouette edges: "
        End If
6056         If sampled < 8 Then
6057             sampled = sampled + 1
6058             If isOutline Then
6059                 If outlineSeen(component) > 0 Then text = text & "; "
            ElseIf counts(component) > 0 Then
6061                 text = text & "; "
            End If
6063             text = text & DrawingMissPoint(record("model0"))
6064             If record("kind") = "line" Then text = text & "-" & DrawingMissPoint(record("model1"))
        End If
6066         If isOutline Then
6067             outlineSeen(component) = outlineSeen(component) + 1
        Else
6069             counts(component) = counts(component) + 1
        End If
    Next record
6072     DrawingMiss = text
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String, Optional ByVal components As Variant, Optional ByVal assemblyName As String, Optional ByVal silhouettes As Boolean = False) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails. An assembly's view is read component by component (AddAssemblyEdges).
    ' silhouettes: the straight silhouette edges of the view (a cylinder's side outline across its axis) are read too, as line records marked silhouette.
    Dim matrix As Variant, raw As Variant, rawOutlines As Variant, found As Collection, record As Object
    Dim convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
    BudgetCheck
6084     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
    BudgetCheck
6087     matrix = view.ModelToViewTransform.ArrayData
6088     drop = ViewDrop(view)
6089     Set found = New Collection
6090     If IsArray(components) Then
6091         AddAssemblyEdges view, components, found, assemblyName, silhouettes
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
    BudgetCheck
6095         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
6096         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
6097         AddEdgeRecords found, raw
6098         If silhouettes Then
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
    BudgetCheck
6101             rawOutlines = view.GetVisibleEntities2(Nothing, swViewEntityType_SilhouetteEdge)
6102             If IsArray(rawOutlines) Then AddSilhouetteRecords found, rawOutlines
        End If
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
    BudgetCheck
6107     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
6108     chosen = -1
6109     For convert = 0 To 1
6110         ok = True
6111         For Each record In found
6112             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
6113             If record("kind") = "line" Then
6114                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
6117         If ok Then
6118             chosen = convert
6119             Exit For
        End If
    Next convert
6122     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
6123     spaceName = IIf(chosen = 0, "model", "view")
6124     For Each record In found
6125         record("model0") = RecordPoint(record, "p0", chosen, matrix)
6126         If record("kind") = "line" Then record("model1") = RecordPoint(record, "p1", chosen, matrix)
    stepLabel = currentIdentity & ": DrawingEdges Exists"
    BudgetCheck
6129         If Not record.Exists("edgeCount") Then
6130             record("edgeCount") = UBound(raw) - LBound(raw) + 1
6131             record("edgeFrame") = IIf(chosen = 0, "identity", "view inverse")
6132             record("askedComponent") = ""
        End If
6134         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
6135         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
6136         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
6139             axis = record("axis")
6140             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
6142             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
6143             If Abs(size - 1#) > 0.000001 Then
6144                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
6146                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
6148                 record("faceOn") = 0
            Else
6150                 record("faceOn") = -1
            End If
6152             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
6155     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
6161     For Each record In records
6162         If record("kind") = "line" Then
6163             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
6164                 Set PlanSingle = record
6165                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
6174     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
    BudgetCheck
6177     For Each key In record.Keys
6178         If IsObject(record(key)) Then
6179             Set copy(key) = record(key)
        Else
6181             copy(key) = record(key)
        End If
    Next key
6184     copy("rung") = rung
6185     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
6191     For Each record In records
6192         If record("kind") = "circle" Then
6193             If record("faceOn") = 1 Then
6194                 centre = record("a")
6195                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
6197                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
6198                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
6208     For Each record In records
6209         If record("kind") = "line" Then
6210             a = record("a")
6211             b = record("b")
6212             runX = b(0) - a(0)
6213             runY = b(1) - a(1)
6214             size = Sqr(runX * runX + runY * runY)
6215             If size > 0.000000001 Then
6216                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
6217                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
6218                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
6219                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
6220                         Set PlanLine = record
6221                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
6232     For Each record In records
6233         If record("kind") = "circle" Then
6234             If NearFlat(record("a"), point) Then
6235                 Set PlanReference = record
6236                 Exit Function
            End If
        End If
    Next record
6240     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
6247     For Each record In records
6248         If record("kind") = "circle" Then
6249             If record("faceOn") = 0 Then
6250                 centre = record("a")
6251                 axisFlat = record("flatAxis")
6252                 runX = point(0) - centre(0)
6253                 runY = point(1) - centre(1)
6254                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
6256                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
6257                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
6268     dx = second(0) - first(0)
6269     dy = second(1) - first(1)
6270     length = Sqr(dx * dx + dy * dy)
6271     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
6272     Set lineRecord = PlanSingle(records, first, second)
6273     If Not lineRecord Is Nothing Then
6274         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6277         DimensionPlan.Add lineRecord
6278         Exit Function
    End If
6280     Set one = PlanReference(records, first, dx / length, dy / length)
6281     Set two = PlanReference(records, second, dx / length, dy / length)
6282     If Not one Is Nothing And Not two Is Nothing Then
6283         If Not one Is two Then
6284             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6287             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6290             DimensionPlan.Add two
6291             Exit Function
        End If
    End If
6294     Set lineRecord = PlanDiameter(records, first, second, length)
6295     If Not lineRecord Is Nothing Then
6296         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6299         DimensionPlan.Add lineRecord
6300         Exit Function
    End If
6302     Set one = PlanRim(records, first, dx / length, dy / length)
6303     Set two = PlanRim(records, second, dx / length, dy / length)
6304     If one Is Nothing And two Is Nothing Then Exit Function
6305     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
6306     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
6307     If one Is Nothing Or two Is Nothing Then Exit Function
6308     If one("entity") Is two("entity") Then Exit Function
6309     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6312     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6315     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
6319     On Error GoTo Failed
6320     Pick entity, appendSelection, 0
6321     TryPick = True
6322     Exit Function
Failed:
6324     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String, picked As Boolean
6330     For Each record In plan
6331         If Len(kinds) > 0 Then kinds = kinds & "+"
6332         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
    BudgetCheck
6336     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
    BudgetCheck
6339     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
    BudgetCheck
6342     doc.ClearSelection2 True
6343     Set pickView = view
6344     i = 0
6345     For Each record In plan
6346         picked = False
    stepLabel = currentIdentity & ": AddDrawingDimension Exists"
    BudgetCheck
6349         If Not record.Exists("silhouette") Then picked = TryPick(record("entity"), i > 0)
6350         If Not picked Then
6351             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
    BudgetCheck
6354             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
6355             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
6357         i = i + 1
    Next record
6359     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
    BudgetCheck
6362     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
    BudgetCheck
6365     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
    BudgetCheck
6368     Set display = doc.AddDimension2(textX, textY, 0#)
6369     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
    BudgetCheck
6372     Set dimensionValue = display.GetDimension2(0)
6373     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
    BudgetCheck
6376     measured = dimensionValue.SystemValue / 0.001
6377     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
    BudgetCheck
6380     doc.ClearSelection2 True
6381     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
6387     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
    BudgetCheck
6390     Set view = drawingInterface.GetFirstView()
6391     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
    BudgetCheck
6394         Set display = view.GetFirstDisplayDimension5()
6395         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
    BudgetCheck
6398             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
6399             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
    BudgetCheck
6402             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
    BudgetCheck
6405             If seen.Exists(key) Then
6406                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
    BudgetCheck
6410                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
    BudgetCheck
6414             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
    BudgetCheck
6418         Set view = view.GetNextView()
    Loop
6420     For i = LBound(expected) To UBound(expected)
6421         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
    BudgetCheck
6424         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
6425         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
    BudgetCheck
6428             seen.Remove key
        Else
6430             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
    BudgetCheck
6435     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
6436     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
    BudgetCheck
6444     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
    BudgetCheck
6447     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
6448     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
    BudgetCheck
6451     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
6452     If Err.Number = 0 Then SaveFile path
6453     failureNumber = Err.Number
6454     failure = Err.Description
6455     failingStep = stepLabel
6456     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
    BudgetCheck
6459     app.SetUserPreferenceIntegerValue swDxfVersion, previous
6460     stepLabel = failingStep
6461     On Error GoTo 0
6462     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
6463     stepLabel = currentIdentity & ": DXF file check"
6464     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
    BudgetCheck
6467     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
    BudgetCheck
6470     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
    BudgetCheck
6473     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
