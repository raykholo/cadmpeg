Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.12.02.1 (the drawings package). It opens the parts read-only and never writes into that folder.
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
' Fixture Builder version 2026.12.02.1 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.12.02.1"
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
164     On Error GoTo Fatal
165     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
168     target = PackageOutputRoot()
169     templateRoot = target
170     templateLogFolder = ""
171     templateNotes = ""
172     Set templateCache = CreateObject("Scripting.Dictionary")
173     finalMessage = PersonalPathReason(target)
174     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
    BudgetCheck
177     Set app = Application.SldWorks
178     Set fs = CreateObject("Scripting.FileSystemObject")
179     runFolder = PackageNewestRun(target)
180     If Not IsUnattended() Then
181         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
183     runFolder = Trim$(runFolder)
184     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
185         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
187     If Len(runFolder) = 0 Then
188         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
189         Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
192     finalMessage = PackageRunFolderReason(runFolder)
193     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
    BudgetCheck
196     If Not fs.FolderExists(runFolder) Then
197         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
198         GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
201     chosenFolder = runFolder
202     hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)
203     runFolder = PackageDescend(chosenFolder, descendNote, hideNames)
204     If Len(descendNote) > 0 Then
205         finalMessage = PackageRunFolderReason(runFolder)
206         If Len(finalMessage) > 0 Then GoTo Cleanup
        ' A personal run: no folder name in the log.
208         If Not hideNames Then
209             If Len(PersonalWhy(runFolder, True)) > 0 Then runFolder = PackageDescend(chosenFolder, descendNote, True)
        End If
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
214     finalMessage = PackageRunFolderNotice(runFolder, personalNote)
215     If Len(finalMessage) > 0 Then GoTo Cleanup
216     finalMessage = PackageTemplateRefusal()
217     If Len(finalMessage) > 0 Then GoTo Cleanup
218     finalMessage = PackageTemplateMissing()
219     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
221     noticeNote = NoticeStep(False)
222     If Len(noticeNote) = 0 Then
223         finalMessage = "Canceled at the user name notice. Nothing was drawn."
224         GoTo Cleanup
    End If
226     For i = 2 To 5
227         rbStatus(i) = ""
    Next i
229     sweepEmptied = ""
230     privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
231     Set nameHolds = CreateObject("Scripting.Dictionary")
232     Set nameFound = CreateObject("Scripting.Dictionary")
233     namesAllowed = False
234     privateKept = False
235     privateCount = 0
236     privateIds = ""
237     privateStuck = ""
238     sweepEmptiedCount = 0
239     sweepListFailed = False
240     sweepAnsiSkipped = False
241     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
244     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
245     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
248     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
251     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
252     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
255     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
    BudgetCheck
258     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
259     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
262     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
    BudgetCheck
265     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
266     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
    BudgetCheck
269     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
    BudgetCheck
272     revision = app.RevisionNumber()
273     pieces = Split(revision, ".")
274     swMajor = CLng(pieces(0))
275     version = CStr(CLng(pieces(0)) + 1992)
276     build = "0"
277     If UBound(pieces) > 0 Then
278         build = pieces(1)
279         For i = 2 To UBound(pieces)
280             build = build & "-" & pieces(i)
        Next i
    End If
    ' The output folder is made when missing and must be writable (one small file made and deleted); if not, the run stops once with the fix.
284     finalMessage = PreflightOutput(fs, target)
285     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
287     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
290     folder = fs.BuildPath(target, outName)
291     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
    BudgetCheck
294     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
295         attempt = attempt + 1
296         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
299         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
    BudgetCheck
303     fs.CreateFolder folder
304     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
    BudgetCheck
307     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
    BudgetCheck
310     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder)) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
311     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
312     TemplateFlush folder
313     PreflightRun folder, "drawing"
314     If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
315     If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
316     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
317     For i = 0 To PackageCount() - 1
318         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
321     NameFinish folder
322     If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
323     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
325     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
326     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
327     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
329     swept = True
330     sweepNotes = PrivacySweep(folder)
331     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
332     zipMade = False
333     If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)        ' a folder that could not be checked, or that still holds a private file, is never zipped
334     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
    BudgetCheck
337     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
338     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
    ' Only the zip that passed every check above is copied to the Desktop (a personal run's zip holds only results.json and the log; the -private files,
    ' the drawings and the PDFs are never copied); the file the person must send is that copy, else the zip where it is.
341     sendPath = ""
342     If zipMade Then sendPath = PlaceOnDesktop(folder)
343     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), sendPath, zipMade, folder)
345     AppendLog folder, "setup", "finish", 0, 0, FinishLogText(finishText, sendPath, folder & ".zip")
346     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
349     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
350     On Error Resume Next
351     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
352     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
353     Resume Cleanup
Cleanup:
355     On Error Resume Next
356     Err.Clear
357     If Len(scanTempDir) > 0 Then ScanTempRemove scanTempDir
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
359     If Len(folder) > 0 And Not swept Then
360         swept = True
361         sweepNotes = PrivacySweep(folder)
362         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
364     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
    BudgetCheck
367     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
368     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
369     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
372     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
373     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
374     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
377     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
378     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
379     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
    BudgetCheck
382     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
383     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
384     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
386     If Len(finalMessage) > 0 Then
        ' The run stopped: say so, that nothing is zipped or sent, and where the log is (the folder is in the neutral root, never a personal one).
388         If Len(folder) > 0 Then finalMessage = finalMessage & vbLf & "The run stopped; there is no file to attach. The log is FixtureDrawings.log in " & folder
389         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
        ' Select the file to send (the Desktop copy, else the zip; the folder when no zip was made); its path is shown whole, the rest is scrubbed.
392         If Len(sendPath) > 0 Then
    stepLabel = currentIdentity & ": main Run"
    BudgetCheck
395             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & sendPath & """", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
    BudgetCheck
399             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
401         Err.Clear
402         MsgBox BoxText(finishText, sendPath), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
410     rootFolder = OUTPUT_FOLDER
411     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
412     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
413     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
419     If Not DriveRooted(runFolder) Then
420         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
428     note = ""
429     why = PersonalWhy(runFolder, True)
430     If Len(why) = 0 Then Exit Function
431     If IsUnattended() Then
432         note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
434         note = "run folder: personal (" & why & "); drawing anyway on OK"
435         Exit Function
    Else
437         note = "run folder: personal (" & why & "); cancelled"
    End If
439     PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
444     PackageCheckScope = "output folder and run folder"
445     If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageModelName() As String
    ' The assembly's own name (its file name without the extension): the one prefix a component name may carry and still be top-level.
    Dim fs As Object
451     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageModelName GetBaseName"
    BudgetCheck
454     PackageModelName = fs.GetBaseName(packagePart)
End Function

Private Function PackageModelFiles() As Variant
    ' The model file names the drawings need, one each (a model two drawings share counts once).
    Dim names() As String, total As Long, i As Long, k As Long, fileName As String, seen As Boolean
460     ReDim names(0 To PackageCount() - 1)
461     For i = 0 To PackageCount() - 1
462         fileName = PackageModel(i) & PackageExtension(i)
463         seen = False
464         For k = 0 To total - 1
465             If names(k) = fileName Then seen = True
        Next k
467         If Not seen Then
468             names(total) = fileName
469             total = total + 1
        End If
    Next i
472     ReDim Preserve names(0 To total - 1)
473     PackageModelFiles = names
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, names As Variant, i As Long
479     Set fs = CreateObject("Scripting.FileSystemObject")
480     names = PackageModelFiles()
481     For i = 0 To UBound(names)
    stepLabel = currentIdentity & ": PackageHeldCount FileExists"
    BudgetCheck
484         If fs.FileExists(folderPath & "\" & CStr(names(i))) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String, ByVal hide As Boolean) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String, shownOwn As String, shownInner As String
493     note = ""
494     PackageDescend = runFolder
495     If PackageHeldCount(runFolder) > 0 Then Exit Function
496     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageDescend GetFileName"
    BudgetCheck
499     ownName = fs.GetFileName(runFolder)
    stepLabel = currentIdentity & ": PackageDescend GetFolder"
    BudgetCheck
502     For Each child In fs.GetFolder(runFolder).SubFolders
        ' A junction or symbolic link (a reparse point) is never descended into.
    stepLabel = currentIdentity & ": PackageDescend Attributes"
    BudgetCheck
506         If (child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1) Then
507             matches = matches + 1
508             Set found = child
        End If
    Next child
511     If matches <> 1 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Path"
    BudgetCheck
514     If PackageHeldCount(found.Path) = 0 Then Exit Function
515     shownOwn = ownName
    stepLabel = currentIdentity & ": PackageDescend Name"
    BudgetCheck
518     shownInner = found.Name
519     If hide Then
520         shownOwn = "(personal, name not logged)"
521         shownInner = "(personal, name not logged)"
    End If
    stepLabel = currentIdentity & ": PackageDescend Name"
    BudgetCheck
525     If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
526         note = "run folder: " & shownOwn & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
528         note = "run folder: " & shownOwn & " holds no part files but one folder, " & shownInner & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    stepLabel = currentIdentity & ": PackageDescend Path"
    BudgetCheck
532     PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String, names As Variant
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
539     Set fs = CreateObject("Scripting.FileSystemObject")
540     names = PackageModelFiles()
541     For i = 0 To UBound(names)
542         fileName = CStr(names(i))
    stepLabel = currentIdentity & ": PackageHoldsText FileExists"
    BudgetCheck
545         If fs.FileExists(folderPath & "\" & fileName) Then
546             heldCount = heldCount + 1
547             If Len(held) > 0 Then held = held & ", "
548             held = held & fileName
        End If
550         If i < 2 Then wanted = wanted & fileName & ", "
    Next i
552     shown = held
553     If heldCount = 0 Then shown = wanted & "..."
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
    BudgetCheck
556     folderCount = fs.GetFolder(folderPath).SubFolders.Count
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
    BudgetCheck
559     otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
560     folderNoun = " folders"
561     If folderCount = 1 Then folderNoun = " folder"
562     fileNoun = " other files"
563     If otherCount = 1 Then fileNoun = " other file"
564     PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(UBound(names) + 1) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
570     On Error Resume Next
571     path = ResolveTemplate("drawing")
572     Err.Clear
573     On Error GoTo 0
574     If Len(path) > 0 Then
575         If Left$(path, 1) <> "<" Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
    End If
End Function

Private Function PackageTemplateMissing() As String
    ' "" or the message that stops the run at once: the drawing template is missing and SolidWorks' own new document cannot make one either.
    Dim path As String
582     needKinds = "drawing"
583     On Error Resume Next
584     path = ResolveTemplate("drawing")
585     If Err.Number <> 0 Then PackageTemplateMissing = Err.Description
586     Err.Clear
587     On Error GoTo 0
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
593     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
    BudgetCheck
596     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
    BudgetCheck
599     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
    BudgetCheck
602         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
603             If best Is Nothing Then
604                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
606                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
    BudgetCheck
612     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String, fs As Object
617     Set fs = CreateObject("Scripting.FileSystemObject")
618     noun = "drawings"
619     If total = 1 Then noun = "drawing"
620     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
622     If privateCount > 0 Then
    stepLabel = currentIdentity & ": FinishMessage GetBaseName"
    BudgetCheck
625         counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing", " drawings") & " (" & privateIds & ") " & IIf(privateCount = 1, "is", "are") & " in the folder " & fs.GetBaseName(zipPath) & "-private, in the shared Public Documents folder, which other users of this computer can read; " & _
            IIf(privateCount = 1, "it is", "they are") & " not in the zip and not published. " & IIf(privateCount = 1, "It carries", "They carry") & " a personal name or path (the run folder is personal, as you agreed)."
    End If
628     If Not privateRun Then counts = Replace(counts, "(the run folder is personal, as you agreed)", "(see the privacy option lines)")
629     counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
630     If Len(privateStuck) > 0 Then
631         FinishMessage = counts & vbLf & "The zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): " & privateStuck & "; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf sweepListFailed Then
633         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent. There is no file to attach: tell Dutchy what this box says."
    ElseIf zipMade And privateCount > 0 And made = privateCount Then
635         FinishMessage = counts & vbLf & "Nothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send." & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    ElseIf zipMade Then
637         FinishMessage = counts & vbLf & "Attach this file in the DM:" & vbLf & zipPath
    Else
639         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
646     channel = FreeFile
647     Open folder & "\FixtureDrawings.log" For Append As #channel
648     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
651     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
660     On Error GoTo Failed
661     Set doc = Nothing
662     Set loadedDocs = Nothing
663     privateKept = False
664     attemptErrorsSaved = False
665     started = Timer
666     identity = PackageId(index)
667     currentIdentity = identity
668     currentFolder = folder
669     Set mitigations = CreateObject("Scripting.Dictionary")
670     Set primaryFailures = CreateObject("Scripting.Dictionary")
671     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
672     apiInputs = "": callInputs = ""
673     stepLabel = identity & ": preflight"
674     status = "failed"
675     files = "[]"
676     Set fs = CreateObject("Scripting.FileSystemObject")
677     Select Case PackageState(index)
        Case 1
679             status = "not_scripted"
680             message = PackageReason(index)
        Case Else
682             If major < 26 Then
683                 status = "not_scripted"
684                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
686                 status = "skipped"
687                 message = "the part file is not in this folder"
            Else
689                 AttemptPackage index, folder
690                 status = "ok"
691                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
692                 If privateRun Then
693                     NameHold identity & ".slddrw", "run folder held user name / profile folder", PersonalNameList(packageFolder)
694                     NameHold identity & ".pdf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
695                     NameHold identity & ".dxf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                End If
            End If
    End Select
699     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
702     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
703     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
704     status = "failed"
705     files = "[]"
706     Resume Finished
Finished:
708     On Error GoTo CleanupFailed
709     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
    BudgetCheck
712         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
    BudgetCheck
715         app.CloseDoc doc.GetTitle()
    End If
717     Set doc = Nothing
718     If Not loadedDocs Is Nothing Then
719         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
    BudgetCheck
722             app.CloseDoc CStr(title)
        Next title
    End If
725     Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
727     If status <> "ok" Then
728         removeFailed = PackageRemoveFiles(folder, identity)
729         If Len(removeFailed) > 0 Then
730             AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
731             If privateRun Or privateKept Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed         ' still in the zipped folder: no zip
732             If Len(message) > 0 Then message = message & "; then "
733             message = message & "removing the files failed: " & removeFailed
734             files = "[]"
        End If
    End If
737     On Error GoTo ReportFailed
738     elapsed = Timer - started
739     If elapsed < 0 Then elapsed = elapsed + 86400#
740     PackageRow identity, status, message, files, version, build, elapsed
741     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
742     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
745     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    ' A row that already has an error keeps it; the close failure is added after it, never in its place.
747     If Len(message) > 0 Then
748         message = message & "; then closing failed: " & failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    Else
750         message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    End If
752     status = "failed"
753     files = "[]"
754     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
757     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub NamePrivateCount(ByVal identity As String)
761     privateCount = privateCount + 1
762     privateIds = privateIds & IIf(Len(privateIds) > 0, ", ", "") & identity
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
767     priorRows = resultRows
768     If Len(priorRows) > 0 Then priorRows = priorRows & ","
769     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""setup"":{""name_opt_in"":" & IIf(namesAllowed, "true", "false") & "},""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "" & "}"
773     resultRows = priorRows & resultRow
774     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
780     Set fs = CreateObject("Scripting.FileSystemObject")
781     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
    BudgetCheck
784         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
    BudgetCheck
787         If fs.FileExists(path) Then
    stepLabel = currentIdentity & ": PackageRemoveFiles Exists"
    BudgetCheck
790             If nameHolds.Exists(identity & CStr(extension)) Then
791                 privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & identity & CStr(extension)
792                 GoTo KeepHeldFile
            End If
794             On Error Resume Next
795             Err.Clear
    stepLabel = currentIdentity & ": PackageRemoveFiles DeleteFile"
    BudgetCheck
798             fs.DeleteFile path
799             If Err.Number <> 0 Then
800                 If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
801                 PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
802                 Err.Clear
            End If
804             On Error GoTo 0
        End If
KeepHeldFile:
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
815     identity = currentIdentity
816     Set loadedDocs = New Collection
817     Set fs = CreateObject("Scripting.FileSystemObject")
818     template = ResolveTemplate("drawing")
819     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
    BudgetCheck
822     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
823     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
824     Require model, "The drawing model could not be opened"
825     Set packageModelDoc = model
    stepLabel = currentIdentity & ": AttemptPackage Add"
    BudgetCheck
828     loadedDocs.Add model.GetTitle()
829     Set doc = NewFromTemplate(template)
830     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
    BudgetCheck
833     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
    BudgetCheck
836     attemptOldErrors = doc.ShowFeatureErrorDialog
837     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
    BudgetCheck
840     doc.ShowFeatureErrorDialog = False
841     BuildPackage index
842     PackageFinish
843     BlankProperties
844     BuildPackageTitle index
845     native = identity & ".slddrw"
846     pdfFile = identity & ".pdf"
847     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
850     SaveFile fs.BuildPath(folder, native)
851     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
854     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
857     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
858     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
    BudgetCheck
861     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
866     stepLabel = currentIdentity & ": " & kind & " file check"
867     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
    BudgetCheck
870     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
    BudgetCheck
873     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
    BudgetCheck
876     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
880     packagePart = packageFolder & "\" & partFile
881     packageComponents = Empty
882     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
883     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
884     Set packageViews = CreateObject("Scripting.Dictionary")
885     Set packageRecords = CreateObject("Scripting.Dictionary")
886     Set packageDrops = CreateObject("Scripting.Dictionary")
887     Set packageSpaces = CreateObject("Scripting.Dictionary")
888     Set packageTitle = CreateObject("Scripting.Dictionary")
889     packageOrder = ""
890     packageDimCount = 0
891     packageRatioN = 1#
892     packageRatioD = 1#
893     packageSheetW = 0.297
894     packageSheetH = 0.21
895     packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
900     packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
908     Set fs = CreateObject("Scripting.FileSystemObject")
909     On Error Resume Next
    stepLabel = currentIdentity & ": PackageBomTemplate GetExecutablePath"
    BudgetCheck
912     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": PackageBomTemplate GetExtensionName"
    BudgetCheck
915     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": PackageBomTemplate BuildPath"
    BudgetCheck
918     candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    stepLabel = currentIdentity & ": PackageBomTemplate FileExists"
    BudgetCheck
921     found = fs.FileExists(candidate)
922     If Err.Number <> 0 Then
923         found = False
924         Err.Clear
    End If
926     On Error GoTo 0
927     If found Then
928         If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
929             AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
930             found = False
        End If
    End If
933     If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
934     PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
943     Set fs = CreateObject("Scripting.FileSystemObject")
944     Set baseView = packageViews("base")
945     x = fractionX * packageSheetW
946     y = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackagePartsList Name"
    BudgetCheck
949     configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
950     template = PackageBomTemplate()
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
    BudgetCheck
953     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackagePartsList GetName2"
    BudgetCheck
956     callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": PackagePartsList SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
959     If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    stepLabel = currentIdentity & ": PackagePartsList InsertBomTable4"
    BudgetCheck
962     Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
    BudgetCheck
965     doc.ClearSelection2 True
966     Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
967     Set tableAnnotation = bomResult
968     Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
969     PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
975     If Len(text) = 0 Or Len(text) > 9 Then Exit Function
976     For i = 1 To Len(text)
977         If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
979     PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
985     text = Trim$(text)
986     opens = InStr(text, "<")
987     Do While opens > 0
988         closes = InStr(opens, text, ">")
989         If closes = 0 Then Exit Do
990         text = Left$(text, opens - 1) & Mid$(text, closes + 1)
991         opens = InStr(text, "<")
    Loop
993     text = LCase$(Trim$(text))
994     If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
995     PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    stepLabel = currentIdentity & ": PackagePartsListCheck RowCount"
    BudgetCheck
1006     rowCount = CLng(tableAnnotation.RowCount)
    stepLabel = currentIdentity & ": PackagePartsListCheck ColumnCount"
    BudgetCheck
1009     columnCount = CLng(tableAnnotation.ColumnCount)
1010     header = -1
1011     nameColumn = -1
1012     quantityColumn = -1
1013     For r = 0 To rowCount - 1
1014         For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1017             cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
1018             If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
1019                 header = r
1020                 quantityColumn = c
            End If
        Next c
    Next r
1024     If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
1025     For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1028         cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
1029         If Len(headerText) > 0 Then headerText = headerText & " | "
1030         headerText = headerText & cell
1031         If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
1033     If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
1034     count = rowCount - 1
1035     If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
1036     ReDim names(count - 1)
1037     ReDim quantities(count - 1)
1038     ReDim used(count - 1)
1039     i = 0
1040     For r = 0 To rowCount - 1
1041         If r <> header Then
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1044             names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
    BudgetCheck
1047             quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
1048             If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
1049             quantities(i) = CLng(quantityText)
1050             If Len(got) > 0 Then got = got & ", "
1051             got = got & names(i) & " " & CStr(quantities(i))
1052             i = i + 1
        End If
    Next r
1055     For k = 0 To UBound(rows)
1056         matched = False
1057         For i = 0 To count - 1
1058             If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
1059                 used(i) = True
1060                 matched = True
1061                 Exit For
            End If
        Next i
1064         If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
1066     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
1073     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
    BudgetCheck
1076     values = sheetObject.GetProperties2()
1077     If Err.Number <> 0 Then
1078         Err.Clear
1079         Exit Function
    End If
1081     On Error GoTo 0
1082     If Not IsArray(values) Then Exit Function
1083     first = LBound(values)
1084     If UBound(values) - first < 6 Then Exit Function
1085     same = False
1086     If UBound(values) - first >= 7 Then same = values(first + 7)
1087     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
1093     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
    BudgetCheck
1096     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
1097     If found = wanted Then Exit Sub
1098     mitigation = "drawing-" & what & "-set"
1099     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
    BudgetCheck
1102     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
    BudgetCheck
1105     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
1106     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
1107     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
1108     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
1113     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
    BudgetCheck
1116     Set sheetObject = drawingInterface.GetCurrentSheet()
1117     Require sheetObject, "The new drawing has no current sheet"
1118     Set packageSheetObject = sheetObject
1119     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
1120     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
1121     properties = PackageSheetProperties(sheetObject)
1122     If paper >= 0 Then
1123         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
1124         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
1125         If CLng(properties(0)) <> paper Then
1126             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
    BudgetCheck
1130             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
1131             properties = PackageSheetProperties(sheetObject)
1132             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
1133             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
1134             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
1137     If Not IsEmpty(properties) Then
1138         packageSheetW = CDbl(properties(5))
1139         packageSheetH = CDbl(properties(6))
    End If
1141     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
    BudgetCheck
1144     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
1145     packageRatioN = numerator
1146     packageRatioD = denominator
1147     properties = PackageSheetProperties(sheetObject)
1148     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
1150         RecordMitigation "drawing-sheet-scale-from-views", True, True
1151         packageScalePending = True
1152         text = "unknown"
    Else
1154         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
1155         text = CStr(CBool(properties(4)))
    End If
1157     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
1163     wanted = packageRatioN / packageRatioD
1164     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1167     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
1169         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
    BudgetCheck
1172         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1175         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
    BudgetCheck
1178         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
1179         If ownD = 0 Then
1180             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
1182             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
1185     If packageScalePending Then
1186         packageScalePending = False
1187         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
    BudgetCheck
1195     doc.ClearSelection2 True
1196     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
    BudgetCheck
1199     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
1200     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
    BudgetCheck
1203     doc.ClearSelection2 True
1204     PackageCheckScale created, what, ownN, ownD
1205     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
1210     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
    BudgetCheck
1213     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
    BudgetCheck
1216     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
1219     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
    BudgetCheck
1222     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
1223     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
    BudgetCheck
1226     doc.ClearSelection2 True
1227     PackageCheckScale created, what, 0#, 0#
1228     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
1233     On Error Resume Next
1234     PackageViewAxis = ViewDrop(view)
1235     If Err.Number <> 0 Then
1236         PackageViewAxis = -1
1237         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
1242     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
    BudgetCheck
1248     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
    BudgetCheck
1251     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
    BudgetCheck
1254     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
    BudgetCheck
1257     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
    BudgetCheck
1260     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
    BudgetCheck
1268     matrix = view.ModelToViewTransform.ArrayData
1269     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
1273     If PackageViewAxis(view) <> axisIndex Then Exit Function
1274     If signValue <> 0 Then
1275         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
1277     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
1282     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
1283     found = PackageViewAxis(created)
1284     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
    BudgetCheck
1288     matrix = created.ModelToViewTransform.ArrayData
1289     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
1290     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
1291     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
1292     Set packageViews("base") = created
1293     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
    BudgetCheck
1296     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
1301     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
1302     found = PackageViewAxis(created)
1303     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
1305         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
    BudgetCheck
1308         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
1309         PackageDeleteView created
1310         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
1311         found = PackageViewAxis(created)
1312         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
1313         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
1315     Set packageViews(direction) = created
1316     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
    BudgetCheck
1319     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
1324     If numerator * packageRatioD <> denominator * packageRatioN Then
1325         ownN = numerator
1326         ownD = denominator
    End If
1328     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
    BudgetCheck
1331     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
1332     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
1333     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
    BudgetCheck
1336     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
1342     On Error Resume Next
1343     Set PackageTryPlan = DimensionPlan(records, first, second)
1344     failureNumber = Err.Number
1345     failure = Err.Description
1346     Err.Clear
1347     On Error GoTo 0
1348     If failureNumber <> 0 Then
1349         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
1350         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
    BudgetCheck
1359     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
    BudgetCheck
1362         If plan(k).Exists("rung") Then
1363             PackageRung = plan(k)("rung")
1364             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
1372     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
    BudgetCheck
1375     Set display = view.GetFirstDisplayDimension5()
1376     Do While Not display Is Nothing
1377         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
    BudgetCheck
1380         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
    BudgetCheck
1384     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
1385     failure = Err.Number
1386     Err.Clear
1387     On Error GoTo 0
1388     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
    Dim outlined As Object, onlyOutlines As Collection, record As Object, silhouetteUsed As Boolean
1395     index = packageDimCount
1396     packageDimCount = packageDimCount + 1
1397     If index = 0 Then
1398         ReDim packageValues(0)
    Else
1400         ReDim Preserve packageValues(index)
    End If
1402     packageValues(index) = valueMm
1403     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
1404     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
1405     labels = Split(packageOrder, ",")
1406     For k = 0 To UBound(labels)
1407         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1410         If Not packageRecords.Exists(key) Then
1411             Set activeView = packageViews(key)
1412             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1413             packageDrops(key) = drop
1414             packageSpaces(key) = spaceName
        End If
1416         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
1417         If Not plan Is Nothing Then
1418             chosen = key
1419             Exit For
        End If
    Next k
1422     If Len(chosen) = 0 And IsArray(packageComponents) Then
        ' A seating rim may be obscured by the other component: show hidden edges and ask again, never invent a reference.
1424         For k = 0 To UBound(labels)
1425             key = CStr(labels(k))
1426             Set activeView = packageViews(key)
    stepLabel = currentIdentity & ": PackageDimension SetDisplayMode3"
    BudgetCheck
1429             If activeView.SetDisplayMode3(False, 1, False, False) Then
1430                 Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1431                 packageDrops(key) = drop
1432                 packageSpaces(key) = spaceName
1433                 Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, drop), FlatPoint(second, drop))
1434                 If Not plan Is Nothing Then
1435                     chosen = key
1436                     RecordMitigation "drawing-assembly-hidden-edges", True, True
1437                     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: hidden edges shown for the assembly dimension " & CStr(valueMm)
1438                     Exit For
                End If
            End If
        Next k
    End If
1443     Set outlined = CreateObject("Scripting.Dictionary")
1444     If Len(chosen) = 0 Then
        ' The side outline of a cylinder seen across its axis (the height of a pin) is a silhouette edge, not a model edge, so no edge list holds it. It is accepted
        ' only as ONE straight silhouette edge SolidWorks reports for the view (swViewEntityType_SilhouetteEdge) whose two ends are exactly the dimension's two
        ' points (never as one reference of a pair); the dimension is still read back at its value. A dimension that no edge or silhouette shows stays a miss.
1448         For k = 0 To UBound(labels)
1449             key = CStr(labels(k))
1450             Set activeView = packageViews(key)
1451             Set outlined(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName(), True)
1452             found = 0
1453             For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1456                 If record.Exists("silhouette") Then found = found + 1
            Next record
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1460             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & activeView.GetName2() & ": " & CStr(found) & " silhouette line" & IIf(found = 1, "", "s") & " read (swViewEntityType_SilhouetteEdge)"
1461             If found > 0 Then
1462                 Set onlyOutlines = New Collection
1463                 For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1466                     If record.Exists("silhouette") Then onlyOutlines.Add record
                Next record
1468                 Set plan = PackageTryPlan(onlyOutlines, FlatPoint(first, drop), FlatPoint(second, drop))
1469                 If Not plan Is Nothing Then
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1472                     If plan.Count = 1 Then
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1475                         If plan(1).Exists("silhouette") Then
1476                             chosen = key
1477                             silhouetteUsed = True
1478                             packageSpaces(key) = spaceName
1479                             RecordMitigation "drawing-dimension-silhouette-edge", True, True
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1482                             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the silhouette edge of view " & activeView.GetName2() & " is the reference for the dimension " & CStr(valueMm)
1483                             Exit For
                        End If
                    End If
                End If
            End If
        Next k
    End If
1490     If Len(chosen) = 0 Then
1491         For k = 0 To UBound(labels)
1492             key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
    BudgetCheck
1495             If outlined.Exists(key) Then
1496                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), outlined(key), valueMm)
            Else
1498                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), packageRecords(key), valueMm)
            End If
        Next k
    End If
1502     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1503     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
    BudgetCheck
1506     outline = activeView.GetOutline()
1507     rung = PackageRung(plan)
1508     If Len(rung) > 0 Then RecordMitigation rung, True, True
1509     On Error Resume Next
1510     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1511     failureNumber = Err.Number
1512     failure = Err.Description
1513     Err.Clear
1514     On Error GoTo 0
1515     If failureNumber <> 0 Then
1516         found = InStr(1, failure, "measured ", vbTextCompare)
1517         stopAt = 0
1518         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1520         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1521             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1523         Err.Raise failureNumber, , failure
    End If
1525     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1526     If silhouetteUsed Then fallbackSuccesses("drawing-dimension-silhouette-edge") = fallbackSuccesses("drawing-dimension-silhouette-edge") + 1
1527     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1532         For k = 1 To plan.Count
1533             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1537         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1538         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
    BudgetCheck
1542     For k = 0 To plan.Count - 1
1543         If k > 0 Then text = text & " + "
1544         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
    BudgetCheck
1548     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1555     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1556     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1557     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1558     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1559     For a = 0 To 1
1560         For b = 0 To 1
1561             For c = 0 To 1
1562                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1563                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1567     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1573     first = LBound(matrix)
1574     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1575     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1576     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
1588     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
    BudgetCheck
1591     matrix = source.ModelToViewTransform.ArrayData
1592     For i = 0 To 2
1593         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
    BudgetCheck
1597     outline = source.GetOutline()
1598     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1599     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1600     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1601     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1602     If PackageBoxFits(matrix, outline) Then
1603         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1607         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
    BudgetCheck
1610         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1611         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1612         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1613         matrix = fitted
1614         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1616     For side = 0 To 1
1617         For i = 0 To 2
1618             point(i) = middle(i)
        Next i
1620         point(cutAxis) = coordinate * 0.001
1621         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1622         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1624     If vertical Then
1625         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1626         firstX = endPoint(0)(0)
1627         secondX = endPoint(0)(0)
1628         firstY = bottomEdge - SECTION_MARGIN
1629         secondY = topEdge + SECTION_MARGIN
    Else
1631         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1632         firstX = leftEdge - SECTION_MARGIN
1633         secondX = rightEdge + SECTION_MARGIN
1634         firstY = endPoint(0)(1)
1635         secondY = endPoint(0)(1)
    End If
1637     placeX = fractionX * packageSheetW
1638     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1641     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
    BudgetCheck
1644     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1647     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
    BudgetCheck
1650     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1651     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1653     readText = ""
1654     On Error Resume Next
1655     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
    BudgetCheck
1658     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
    BudgetCheck
1661     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
    BudgetCheck
1664     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1665     If Err.Number <> 0 Then
1666         readText = ""
1667         Err.Clear
    End If
1669     On Error GoTo 0
1670     If Len(readText) = 0 Then
1671         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1673         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
    BudgetCheck
1677     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1679         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1682         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
1685         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
    BudgetCheck
1688         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1689         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
    BudgetCheck
1693     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1694     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
    BudgetCheck
1697     doc.ClearSelection2 True
1698     PackageCheckScale created, "section", 0#, 0#
1699     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1702     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
    BudgetCheck
1705     Set sectionData = created.GetSection()
1706     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
    BudgetCheck
1709     labelText = CStr(sectionData.GetLabel())
1710     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1711     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
    BudgetCheck
1714     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1720     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1721     If Len(listing) = 0 Then listing = "no dimensions"
1722     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1728     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
    BudgetCheck
1731     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
    BudgetCheck
1734     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
    BudgetCheck
1737     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1738         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1740     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1746     shown = False
1747     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
    BudgetCheck
1750     Set titleBlock = packageSheetObject.TitleBlock
1751     If Err.Number <> 0 Then
1752         Err.Clear
1753         Set titleBlock = Nothing
    End If
1755     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
    BudgetCheck
1758         notes = titleBlock.GetNotes()
1759         If Err.Number <> 0 Then
1760             Err.Clear
1761             notes = Empty
        End If
    End If
1764     On Error GoTo 0
1765     If Not titleBlock Is Nothing Then
1766         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
    BudgetCheck
1769         For Each key In packageTitle.Keys
1770             found = False
1771             If IsArray(notes) Then
1772                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
    BudgetCheck
1775                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1778             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
    BudgetCheck
1783     For Each key In packageTitle.Keys
1784         If Len(names) > 0 Then names = names & ", "
1785         names = names & CStr(key)
    Next key
1787     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1789         RecordMitigation "title-block-property-only", True, True
1790         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1791         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1793         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1798     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1802     Select Case index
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
1817     Select Case index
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
1833     PackageExtension = ".sldprt"
1834     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1840     PackageDocType = swDocPART
1841     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1846     Select Case index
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
1861     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1866     Select Case index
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
1881     Select Case index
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
1896     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1897     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1898     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1899     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1900     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1901     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1902     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1903     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1904     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1905     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1906     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1907     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1911     PackageProperty "Title", "F04a drawing"
1912     PackageProperty "DrawnBy", "Fixture Builder"
1913     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1917     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1918     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1919     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1920     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1921     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1922     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1923     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1924     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1925     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1926     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1927     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1931     PackageProperty "Title", "D04a drawing"
1932     PackageProperty "DrawnBy", "Fixture Builder"
1933     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1937     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1938     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1939     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1940     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1941     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1942     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1943     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1944     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1945     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1946     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1947     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1948     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1952     PackageProperty "Title", "D06a drawing"
1953     PackageProperty "DrawnBy", "Fixture Builder"
1954     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1958     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1959     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1960     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1961     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1962     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1963     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1964     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1965     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1966     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1967     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1968     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1969     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1973     PackageProperty "Title", "P03a drawing"
1974     PackageProperty "DrawnBy", "Fixture Builder"
1975     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1979     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1980     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1981     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1982     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1983     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1984     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1985     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1986     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1987     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1988     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1989     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1990     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1994     PackageProperty "Title", "P03b drawing"
1995     PackageProperty "DrawnBy", "Fixture Builder"
1996     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
2000     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
2001     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2002     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2003     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2004     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2005     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2006     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
2007     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
2008     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
2009     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
2010     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
2011     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
2012     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
2016     PackageProperty "Title", "P07a drawing"
2017     PackageProperty "DrawnBy", "Fixture Builder"
2018     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
2022     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
2023     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2024     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2025     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2026     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2027     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2028     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
2029     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
2030     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
2031     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
2032     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
2036     PackageProperty "Title", "P08a drawing"
2037     PackageProperty "DrawnBy", "Fixture Builder"
2038     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
2042     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
2043     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2044     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2045     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2046     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2047     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2048     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2049     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2050     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2051     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
2052     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
2053     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
2057     PackageProperty "Title", "P06a drawing"
2058     PackageProperty "DrawnBy", "Fixture Builder"
2059     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
2063     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
2064     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2065     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2066     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2067     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2068     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2069     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
2070     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
2071     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2072     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
2073     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
2074     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
2078     PackageProperty "Title", "P06b drawing"
2079     PackageProperty "DrawnBy", "Fixture Builder"
2080     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
2084     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
2085     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
2086     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
2087     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
2088     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
2089     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
2090     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
2091     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
2092     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
2093     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
2094     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
2095     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
2096     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
2100     PackageProperty "Title", "F10a drawing"
2101     PackageProperty "DrawnBy", "Fixture Builder"
2102     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
    ' Only FIXTURE_UNATTENDED=1 (a queued run). SESSIONNAME is empty inside SolidWorks' VBA on a normal desktop (2026.11.29.1 field run),
    ' so it must never decide this; the name box has its own 120 s timeout to Cancel.
2108     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
    BudgetCheck
2115     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
    BudgetCheck
2118     parent = fs.GetParentFolderName(path)
2119     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
    BudgetCheck
2122     fs.CreateFolder path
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
2136     On Error Resume Next
2137     If variable = "MYDOCUMENTS" Then
2138         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
2140         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
2141         If value = "%" & variable & "%" Then value = ""
    End If
2143     If Err.Number <> 0 Then value = ""
2144     Err.Clear
2145     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
2150     pub = Replace(EnvText("PUBLIC"), "/", "\")
2151     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
2152         pub = Left$(pub, Len(pub) - 1)
    Loop
2154     If Len(pub) = 0 Then
2155         result = "C:\FixtureBuilder"
    Else
2157         result = pub & "\Documents\FixtureBuilder"
    End If
2159     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
2163     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
2171     inside = (Len(user) >= 3)
2172     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
2173     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
2177     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
2183     If Len(needle) > 0 Then
2184         pos = InStr(1, text, needle, vbBinaryCompare)
2185         Do While pos > 0 And Not found
2186             before = ""
2187             after = ""
2188             If pos > 1 Then before = Mid$(text, pos - 1, 1)
2189             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
2190             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
2191             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
2194     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
2199     If Len(needle) > 0 Then hit = (part = needle)
2200     If Len(needle) > 0 And Not hit Then
2201         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
2203     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
2208     p = LCase$(Replace(Trim$(path), "/", "\"))
2209     Do While Len(p) > 0 And Right$(p, 1) = "\"
2210         p = Left$(p, Len(p) - 1)
    Loop
2212     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
2216     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
2221     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
2222     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
2226     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
2233     t = Trim$(path)
2234     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
2244     p = NormalPath(path)
2245     profile = NormalPath(EnvText("USERPROFILE"))
2246     names(0) = LCase$(EnvText("USERNAME"))
2247     names(1) = LeafOf(profile)
2248     machines(0) = LCase$(EnvText("COMPUTERNAME"))
2249     machines(1) = LCase$(EnvText("USERDOMAIN"))
2250     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
2251     roots(0) = NormalPath(EnvText("OneDrive"))
2252     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
2253     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
2254     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
2255     parts = Split(p, "\")
2256     If identity Then
2257         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
2259     If Len(why) = 0 And identity Then
2260         For k = 0 To 3
2261             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
2264     If Len(why) = 0 And identity Then
2265         For k = 0 To 1
2266             If Len(names(k)) > 0 Then
2267                 For i = 0 To UBound(parts)
2268                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
2273     If Len(why) = 0 And identity Then
2274         For k = 0 To 2
2275             For i = 0 To UBound(parts)
2276                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
2280     If Len(why) = 0 And identity Then
2281         For i = 0 To UBound(parts)
2282             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
2285     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
2286     If Len(why) = 0 Then
2287         For i = 0 To UBound(parts) - 1
2288             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
2293     If Len(why) = 0 Then
2294         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
2296     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
2301     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
2302     If Len(why) = 0 Then
2303         PersonalPathReason = ""
    Else
2305         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
2311     why = PersonalWhy(path, True)
2312     If Len(why) = 0 Then
2313         PersonalTemplateReason = ""
    Else
2315         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
2323     For i = 1 To Len(text)
2324         ch = Mid$(text, i, 1)
2325         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
2326         result = result & ch
    Next i
2328     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
2333     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
2339     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
2345     result = text
2346     If Len(needle) > 0 Then
2347         If NameInsideComponents(LCase$(needle)) Then
2348             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
2349             result = regex.Replace(result, "$1" & marker)
        Else
2351             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
2352             result = regex.Replace(result, "$1" & marker)
        End If
    End If
2355     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
2366     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
2367     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
2368     result = text
2369     Set regex = CreateObject("VBScript.RegExp")
2370     regex.Global = True
2371     regex.IgnoreCase = True
2372     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2373     result = regex.Replace(result, "$1<user>$2<path>")
2374     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
2375     result = regex.Replace(result, "$1<user>")
2376     roots(0) = EnvText("USERPROFILE")
2377     roots(1) = EnvText("OneDrive")
2378     roots(2) = EnvText("OneDriveCommercial")
2379     roots(3) = EnvText("MYDOCUMENTS")
2380     roots(4) = EnvText("OneDriveConsumer")
2381     For k = 0 To 4
2382         If Len(roots(k)) > 0 Then
2383             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2384             result = regex.Replace(result, "<user>$1<path>")
2385             regex.Pattern = RootPattern(roots(k))
2386             result = regex.Replace(result, "<user>")
        End If
    Next k
2389     names(0) = EnvText("USERNAME")
2390     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2392     If Len(names(1)) > Len(names(0)) Then
2393         swap = names(0)
2394         names(0) = names(1)
2395         names(1) = swap
    End If
2397     machines(0) = EnvText("COMPUTERNAME")
2398     machines(1) = EnvText("USERDOMAIN")
2399     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2400     For k = 0 To 1
2401         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2403     For k = 0 To 2
2404         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2406     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2407     result = regex.Replace(result, "$1<share>")
2408     PrivacyScrub = result
End Function

Private Function BoxText(ByVal text As String, ByVal keepPath As String) As String
    ' The text of a finish box: everything goes through PrivacyScrub except the one path to the file to attach, which is shown whole because only
    ' this computer sees the box (the Desktop path carries the user name). Logs never use this: they get PrivacyScrub's text.
    Dim p As Long
2415     If Len(keepPath) > 0 Then p = InStr(1, text, keepPath, vbBinaryCompare)
2416     If p = 0 Then
2417         BoxText = PrivacyScrub(text)
    Else
2419         BoxText = PrivacyScrub(Left$(text, p - 1)) & keepPath & PrivacyScrub(Mid$(text, p + Len(keepPath)))
    End If
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2425     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function PlaceOnDesktop(ByVal folder As String) As String
    ' The file the person must send. Called only for a zip that MakeZip made (the sweep, the personal-run rules and the -private handling all
    ' passed): that zip is copied to the Desktop, and the copy is the file; if the Desktop is missing or the copy fails, the zip stays where it is and
    ' is the file. The log says "copied to the Desktop" (no path) or why not. Nothing but the zip is ever copied.
    Dim copied As String, why As String
2433     PlaceOnDesktop = folder & ".zip"
2434     If CopyToDesktop(folder & ".zip", copied, why) Then
2435         PlaceOnDesktop = copied
2436         AppendLog folder, "setup", "desktop", 0, 0, "copied to the Desktop"
    Else
2438         AppendLog folder, "setup", "desktop", 0, 0, "Desktop copy: not made (" & why & "); the zip stays in the output folder"
    End If
End Function

Private Function CopyToDesktop(ByVal zipPath As String, ByRef copied As String, ByRef why As String) As Boolean
    ' Copies the one checked zip to the Desktop as Windows resolves it (DesktopFolder). Never raises; why is "" or the reason, without a path.
    Dim fs As Object, desktop As String, target As String
2445     On Error GoTo Failed
2446     copied = ""
2447     why = ""
2448     If sweepListFailed Or Len(privateStuck) > 0 Or LCase$(Right$(zipPath, 4)) <> ".zip" Then
2449         why = "no checked zip to copy"
2450         Exit Function
    End If
2452     If Not ZipReady(zipPath) Then
2453         why = "no checked zip to copy"
2454         Exit Function
    End If
2456     desktop = DesktopFolder(why)
2457     If Len(desktop) = 0 Then
2458         why = "Windows names no Desktop folder"
2459         Exit Function
    End If
2461     Set fs = CreateObject("Scripting.FileSystemObject")
2462     If Not fs.FolderExists(desktop) Then
2463         why = "the Desktop folder is missing"
2464         Exit Function
    End If
2466     target = fs.BuildPath(desktop, fs.GetFileName(zipPath))
2467     fs.CopyFile zipPath, target, True
2468     If fs.FileExists(target) Then
2469         If fs.GetFile(target).Size = fs.GetFile(zipPath).Size Then
2470             copied = target
2471             CopyToDesktop = True
2472             Exit Function
        End If
    End If
2475     why = "the copy is not the same size"
2476     GoTo Partial
Failed:
2478     why = "error " & CStr(Err.Number) & ": " & PrivacyScrub(Err.Description)
2479     Err.Clear
Partial:
2481     On Error Resume Next
2482     If Len(target) > 0 Then
2483         If fs.FileExists(target) Then fs.DeleteFile target, True
    End If
2485     Err.Clear
End Function

Private Function DesktopFolder(ByRef why As String) As String
    ' The Desktop as Windows resolves it: WScript.Shell SpecialFolders("Desktop"), then Shell.Application's Desktop namespace when that is empty. Never a
    ' typed or USERPROFILE-built path. "" when neither answers.
    Dim found As String
2492     On Error Resume Next
2493     found = CStr(CreateObject("WScript.Shell").SpecialFolders("Desktop"))
2494     If Err.Number <> 0 Then
2495         found = ""
2496         Err.Clear
    End If
2498     If Len(Trim$(found)) = 0 Then
2499         found = CStr(CreateObject("Shell.Application").Namespace(0).Self.Path)
2500         If Err.Number <> 0 Then
2501             found = ""
2502             Err.Clear
        End If
    End If
2505     DesktopFolder = Trim$(found)
2506     Err.Clear
End Function

Private Function FinishLogText(ByVal text As String, ByVal attachPath As String, ByVal zipPath As String) As String
    ' The finish text for the log: the Desktop path is never written; <Desktop>\<zip name> stands in for it.
2511     FinishLogText = text
2512     If Len(attachPath) > 0 And attachPath <> zipPath Then FinishLogText = Replace(text, attachPath, "<Desktop>\" & CreateObject("Scripting.FileSystemObject").GetFileName(zipPath))
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2518     On Error Resume Next
2519     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
    BudgetCheck
2522     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
    BudgetCheck
2525     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2526     If Err.Number <> 0 Then ZipReady = False
2527     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the zip error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2533     On Error Resume Next
2534     Set fs = CreateObject("Scripting.FileSystemObject")
2535     If fs.FileExists(errorFile) Then
2536         Set stream = fs.OpenTextFile(errorFile, 1)
2537         text = stream.ReadAll
2538         stream.Close
    End If
2540     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2541     If Len(text) > 300 Then text = Left$(text, 300)
2542     If Len(text) = 0 Then text = "no error text"
2543     ZipErrorHead = PrivacyScrub(text)
2544     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2550     On Error Resume Next
2551     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
    BudgetCheck
2554     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
    BudgetCheck
2557     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2558     Err.Clear
End Sub

Private Sub ScanTempRemove(ByVal tempDir As String)
    ' The per-run scan folder under the Windows temp folder holds only files the scan wrote: remove them, then the empty folder.
    ' Never a recursive folder delete; an error here is left to the caller's Err check.
    Dim fs As Object
2565     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempRemove FolderExists"
    BudgetCheck
2568     If Not fs.FolderExists(tempDir) Then Exit Sub
    stepLabel = currentIdentity & ": ScanTempRemove GetFolder"
    BudgetCheck
2571     If fs.GetFolder(tempDir).Files.Count > 0 Then fs.DeleteFile fs.BuildPath(tempDir, "*"), True
2572     RmDir tempDir
End Sub

Private Function ScanTempInFolder(ByVal folder As String) As Boolean
    Dim fs As Object, item As Object
2577     On Error GoTo Failed
2578     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
    BudgetCheck
2581     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
    BudgetCheck
2584         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    Next item
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
    BudgetCheck
2588     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
    BudgetCheck
2591         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    stepLabel = currentIdentity & ": ScanTempInFolder Path"
    BudgetCheck
2594         If ScanTempInFolder(item.Path) Then ScanTempInFolder = True: Exit Function
    Next item
2596     Exit Function
Failed:
2598     ScanTempInFolder = True
End Function

Private Function ZipInMacro(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' The zip, written by the macro itself (2026.12.02.1: no PowerShell anywhere): stored entries with CRC-32, the folder's own name as the top folder, as
    ' the earlier zip step made it. A failure is written to errorFile (ASCII, scrubbed). True only if WriteZip finished, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim fs As Object, channel As Integer, wrote As Boolean
2606     ZipRemoveOld folder
2607     Set fs = CreateObject("Scripting.FileSystemObject")
2608     On Error GoTo Failed
2609     wrote = WriteZip(folder, folder & ".zip")
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2612     ZipInMacro = wrote And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
2613     Exit Function
Failed:
2615     On Error Resume Next
2616     Close
2617     channel = FreeFile
2618     Open errorFile For Output As #channel
2619     Print #channel, PrivacyScrub(Err.Description)
2620     Close #channel
    stepLabel = currentIdentity & ": ZipInMacro FileExists"
    BudgetCheck
2623     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
2624     ZipInMacro = False
End Function

Private Sub ZipCollect(ByVal fs As Object, ByVal folder As String, ByVal prefix As String, ByRef names As Collection, ByRef paths As Collection)
    ' Every file under folder, in the order the folder lists them, with its name inside the zip (prefix + "/" + the path below the folder).
    Dim item As Object
    stepLabel = currentIdentity & ": ZipCollect GetFolder"
    BudgetCheck
2632     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ZipCollect Add"
    BudgetCheck
2635         names.Add prefix & "/" & item.Name
    stepLabel = currentIdentity & ": ZipCollect Add"
    BudgetCheck
2638         paths.Add item.Path
    Next item
    stepLabel = currentIdentity & ": ZipCollect GetFolder"
    BudgetCheck
2642     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ZipCollect Path"
    BudgetCheck
2645         ZipCollect fs, item.Path, prefix & "/" & item.Name, names, paths
    Next item
End Sub

' Zip signatures in decimal: 67324752 = PK\3\4 local header, 33639248 = PK\1\2 central entry, 101010256 = PK\5\6 end record.
' CRC-32 polynomial -306674912 = EDB88320 hex. Entries are stored (method 0), version 20, no flags.
Private Function WriteZip(ByVal folder As String, ByVal targetZip As String) As Boolean
    Dim fs As Object, names As Collection, paths As Collection, zf As Integer, src As Integer, data() As Byte, nameBytes() As Byte
    Dim entryNames() As String, crcs() As Long, sizes() As Long, offsets() As Long, times() As Integer, dates() As Integer
    Dim n As Long, i As Long, size As Long, crc As Long, cdStart As Long, cdSize As Long, stamp As Date, leaf As String
2655     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": WriteZip GetFileName"
    BudgetCheck
2658     leaf = fs.GetFileName(folder)
2659     Set names = New Collection
2660     Set paths = New Collection
2661     ZipCollect fs, folder, leaf, names, paths
    stepLabel = currentIdentity & ": WriteZip Count"
    BudgetCheck
2664     n = names.Count
2665     If n = 0 Then Exit Function
    stepLabel = currentIdentity & ": WriteZip FileExists"
    BudgetCheck
2668     If fs.FileExists(targetZip) Then fs.DeleteFile targetZip, True
2669     ReDim entryNames(0 To n - 1): ReDim crcs(0 To n - 1): ReDim sizes(0 To n - 1): ReDim offsets(0 To n - 1)
2670     ReDim times(0 To n - 1): ReDim dates(0 To n - 1)
2671     zf = FreeFile
2672     Open targetZip For Binary Access Write As #zf
2673     For i = 0 To n - 1
2674         entryNames(i) = CStr(names(i + 1))
    stepLabel = currentIdentity & ": WriteZip GetFile"
    BudgetCheck
2677         size = fs.GetFile(CStr(paths(i + 1))).Size
2678         If size > 0 Then
2679             ReDim data(0 To size - 1)
2680             src = FreeFile
2681             Open CStr(paths(i + 1)) For Binary Access Read As #src
2682             Get #src, 1, data
2683             Close #src
        End If
2685         crc = Crc32(data, size)
    stepLabel = currentIdentity & ": WriteZip GetFile"
    BudgetCheck
2688         stamp = fs.GetFile(CStr(paths(i + 1))).DateLastModified
2689         times(i) = DosTime(stamp)
2690         dates(i) = DosDate(stamp)
2691         crcs(i) = crc
2692         sizes(i) = size
2693         offsets(i) = Seek(zf) - 1
2694         nameBytes = ZipNameBytes(entryNames(i))
2695         PutL zf, 67324752
2696         PutI zf, 20: PutI zf, 0: PutI zf, 0
2697         PutI zf, times(i): PutI zf, dates(i)
2698         PutL zf, crc: PutL zf, size: PutL zf, size
2699         PutI zf, UBound(nameBytes) + 1: PutI zf, 0
2700         Put #zf, , nameBytes
2701         If size > 0 Then Put #zf, , data
2702         Erase data
    Next i
2704     cdStart = Seek(zf) - 1
2705     For i = 0 To n - 1
2706         nameBytes = ZipNameBytes(entryNames(i))
2707         PutL zf, 33639248
2708         PutI zf, 20: PutI zf, 20: PutI zf, 0: PutI zf, 0
2709         PutI zf, times(i): PutI zf, dates(i)
2710         PutL zf, crcs(i): PutL zf, sizes(i): PutL zf, sizes(i)
2711         PutI zf, UBound(nameBytes) + 1: PutI zf, 0: PutI zf, 0
2712         PutI zf, 0: PutI zf, 0: PutL zf, 0
2713         PutL zf, offsets(i)
2714         Put #zf, , nameBytes
    Next i
2716     cdSize = Seek(zf) - 1 - cdStart
2717     PutL zf, 101010256
2718     PutI zf, 0: PutI zf, 0: PutI zf, n: PutI zf, n
2719     PutL zf, cdSize: PutL zf, cdStart: PutI zf, 0
2720     Close #zf
    stepLabel = currentIdentity & ": WriteZip FileExists"
    BudgetCheck
2723     WriteZip = fs.FileExists(targetZip)
End Function

Private Function ZipNameBytes(ByVal text As String) As Byte()
    ' The entry name as ASCII bytes (the names are our own: recipe ids, results.json, the log); anything else becomes a question mark.
    Dim bytes() As Byte, i As Long, code As Long
2729     ReDim bytes(0 To Len(text) - 1)
2730     For i = 1 To Len(text)
2731         code = AscW(Mid$(text, i, 1))
2732         If code < 32 Or code > 126 Then code = 63
2733         bytes(i - 1) = CByte(code)
    Next i
2735     ZipNameBytes = bytes
End Function

Private Sub PutL(ByVal channel As Integer, ByVal value As Long)
2739     Put #channel, , value
End Sub

Private Sub PutI(ByVal channel As Integer, ByVal value As Long)
    Dim v As Integer
2744     If value > 32767 Then value = value - 65536
2745     v = CInt(value)
2746     Put #channel, , v
End Sub

Private Function Crc32(ByRef data() As Byte, ByVal size As Long) As Long
2750     Static table(0 To 255) As Long, ready As Boolean
    Dim i As Long, j As Long, c As Long
2752     If Not ready Then
2753         For i = 0 To 255
2754             c = i
2755             For j = 0 To 7
2756                 If (c And 1) <> 0 Then
2757                     c = (((c And -2) \ 2) And 2147483647) Xor -306674912
                Else
2759                     c = ((c And -2) \ 2) And 2147483647
                End If
            Next j
2762             table(i) = c
        Next i
2764         ready = True
    End If
2766     c = -1
2767     For i = 0 To size - 1
2768         c = table((c Xor data(i)) And 255) Xor (((c And -256) \ 256) And 16777215)
    Next i
2770     Crc32 = Not c
End Function

Private Function DosTime(ByVal d As Date) As Integer
    Dim v As Long
2775     v = Hour(d) * 2048& + Minute(d) * 32& + Second(d) \ 2
2776     If v > 32767 Then v = v - 65536
2777     DosTime = CInt(v)
End Function

Private Function DosDate(ByVal d As Date) As Integer
    Dim v As Long
2782     v = (Year(d) - 1980) * 512& + Month(d) * 32& + Day(d)
2783     If v > 32767 Then v = v - 65536
2784     DosDate = CInt(v)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2792     On Error GoTo Failed
2793     zipPath = folder & ".zip"
2794     Set fs = CreateObject("Scripting.FileSystemObject")
2795     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
    BudgetCheck
2798     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
    BudgetCheck
2801     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
    BudgetCheck
2804     stream.Close
2805     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2808     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2811     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
    BudgetCheck
2814     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
    BudgetCheck
2817     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2818     started = Now
2819     lastSize = -1
2820     Do While DateDiff("s", started, Now) < 120
2821         pause = Timer + 0.25
2822         Do While Timer >= pause - 0.25 And Timer < pause
2823             DoEvents
        Loop
2825         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
    BudgetCheck
2828         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
    BudgetCheck
2831         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
    BudgetCheck
2834             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2835             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
    BudgetCheck
2838                 If innerSpace.Items.Count >= wanted And size > 22 Then
2839                     If size = lastSize Then steady = steady + 1 Else steady = 0
2840                     If steady >= 8 Then
2841                         complete = True
2842                         Exit Do
                    End If
                End If
            End If
        End If
2847         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2850     ZipWithShell = complete And ZipReady(zipPath)
2851     Exit Function
Failed:
2853     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2859     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
    BudgetCheck
2862         If mitigations.Exists(CStr(itemName)) Then
2863             If Len(text) > 0 Then text = text & " "
2864             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2867     ZipMitigationLine = "mitigations: " & text
End Function

Private Function PrivateRunExtra(ByVal folder As String) As String
    ' "" when the folder holds exactly the files a personal run may zip (results.json, FixtureDrawings.log) and no subfolder; else the other names
    ' (names only), or "a folder that could not be listed".
    Dim fs As Object, item As Object, names As String, leaf As String
2874     On Error GoTo unreadable
2875     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
    BudgetCheck
2878     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2881         leaf = LCase$(CStr(item.Name))
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2884         If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name)
    Next item
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
    BudgetCheck
2888     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
    BudgetCheck
2891         names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name) & " (a folder)"
    Next item
2893     PrivateRunExtra = names
2894     Exit Function
unreadable:
2896     PrivateRunExtra = "a folder that could not be listed"
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. The zip is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second try with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String, extra As String
2905     zipPath = folder & ".zip"
2906     errorFile = folder & "-zip-error.txt"
2907     On Error Resume Next
2908     ZipRemoveOld folder
    ' A personal run (the drawings package, after OK): every drawing is private and was moved out, so the folder must hold exactly results.json and
    ' FixtureDrawings.log. Checked before every zip route (the in-macro zip and the Shell.Application fallback zip the whole folder):
    ' anything else there, or a folder that cannot be listed, means no zip.
2912     If ScanTempInFolder(folder) Then
2913         AppendLog folder, "setup", "zip", 0, 0, "zip refused: scan temp in output folder"
2914         Exit Function
    End If
2916     If Len(privateStuck) > 0 Then Exit Function
2917     If privateRun And Not namesAllowed Then
2918         extra = PrivateRunExtra(folder)
2919         If Len(extra) > 0 Then
2920             AppendLog folder, "setup", "zip", 0, 0, "zip: not made: on a personal run the folder may hold only results.json and FixtureDrawings.log; it also holds " & extra
2921             privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & extra
2922             MakeZip = False
2923             Exit Function
        End If
    End If
2926     If ZipInMacro(folder, errorFile) Then MakeZip = True: Exit Function
2927     Err.Clear
2928     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
2929     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
    BudgetCheck
2932     app.CloseAllDocuments True
2933     Err.Clear
2934     If ZipInMacro(folder, errorFile) Then
2935         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
2936         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second try wrote the zip"
2937         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
2938         MakeZip = True: Exit Function
    End If
2940     Err.Clear
2941     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
2942     RecordMitigation "zip-shell-application", True, True
2943     If ZipWithShell(folder) Then
2944         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
2945         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
2946         MakeZip = True
    Else
2948         Err.Clear
2949         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
2951     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function BudgetElapsed() As Double
    ' Seconds since the recipe started, midnight-safe (Timer restarts at midnight).
    Dim seconds As Double
2957     seconds = Timer - budgetStart
2958     If seconds < 0 Then seconds = seconds + 86400#
2959     BudgetElapsed = seconds
End Function

Private Sub BudgetCheck()
    ' Called after every step label is set: a recipe that has run over BUDGET_SECONDS is stopped here. The message is kept, so the next step of the same
    ' recipe stops again if a retry ladder (On Error Resume Next) swallowed this one; no further candidates or retries get anywhere.
2965     If Not budgetOn Then Exit Sub
2966     If BudgetElapsed() <= BUDGET_SECONDS Then Exit Sub
2967     If Len(budgetTripped) = 0 Then budgetTripped = "time budget: over " & CStr(BUDGET_SECONDS) & " s at " & stepLabel
2968     Err.Raise vbObjectError + 513, , budgetTripped
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
2973     needle = """status"":" & Quote(status) & ",""error"""
2974     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
2980     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
2981     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
2986     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
2989     TryTopologySelect = topology.Select4(appendSelection, data)
2990     Exit Function
Failed:
2992     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
2997     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
2998     mitigations(itemName) = mitigations(itemName) + 1
2999     If primaryFailed Then
3000         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
3001         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
3002         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
3008     For Each itemName In mitigations.Keys
3009         If Len(entries) > 0 Then entries = entries & " "
3010         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
3011         If primaryFailures.Exists(itemName) Then
3012             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
3015     If Len(entries) = 0 Then entries = "none"
3016     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
3021     For Each itemName In mitigations.Keys
3022         If Len(entries) > 0 Then entries = entries & ","
3023         counts = "{""count"":" & CStr(mitigations(itemName))
3024         If primaryFailures.Exists(itemName) Then
3025             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
3027         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
3029     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
3034     Set fs = CreateObject("Scripting.FileSystemObject")
3035     If Len(tried) > 0 Then tried = tried & "; "
3036     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
    BudgetCheck
3039     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    ' The template for a kind, once per run (2026.12.02.1): a file path, or a stand-in that NewFromTemplate understands (<NewPart>, <NewAssembly>,
    ' <Empty>, <EmptyDrawing>). A kind with no template at all is cached too, so it is looked for once and says the same thing each time.
    Dim found As String
3046     If templateCache Is Nothing Then Set templateCache = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": ResolveTemplate Exists"
    BudgetCheck
3049     If templateCache.Exists(kind) Then
3050         found = CStr(templateCache(kind))
3051         If Left$(found, 1) = "!" Then Err.Raise 5, , Mid$(found, 2)
3052         ResolveTemplate = found
3053         Exit Function
    End If
3055     On Error GoTo Missing
3056     found = FindTemplate(kind)
3057     On Error GoTo 0
3058     templateCache(kind) = found
3059     ResolveTemplate = found
3060     Exit Function
Missing:
3062     templateCache(kind) = "!" & Err.Description
3063     Err.Raise 5, , Err.Description
End Function

Private Sub TemplateSay(ByVal text As String)
    ' What the template search did, for the log: written at once when the run folder exists, else kept until it does.
3068     If Len(templateLogFolder) > 0 Then
3069         AppendLog templateLogFolder, "setup", "template", 0, 0, text
    Else
3071         templateNotes = templateNotes & text & vbLf
    End If
End Sub

Private Sub TemplateFlush(ByVal folder As String)
    Dim noteText As Variant
3077     templateLogFolder = folder
3078     For Each noteText In Split(templateNotes, vbLf)
3079         If Len(CStr(noteText)) > 0 Then AppendLog folder, "setup", "template", 0, 0, CStr(noteText)
    Next noteText
3081     templateNotes = ""
End Sub

Private Function FindTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String, mode As Long
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String, roots As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
    Dim budget As Long, hit As String, firstAny As String
3089     Set fs = CreateObject("Scripting.FileSystemObject")
3090     Select Case kind
        Case "part"
3092             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot": mode = 1
        Case "assembly"
3094             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot": mode = 2
        Case "drawing"
3096             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot": mode = 3
    End Select
    stepLabel = currentIdentity & ": FindTemplate GetExtensionName"
    BudgetCheck
3100     extension = fs.GetExtensionName(filename)
3101     If Len(override) > 0 Then
3102         candidate = TryTemplate(override, tried)
3103         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3106             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (the override in the macro)"
3107             FindTemplate = candidate
3108             Exit Function
        End If
    End If
    stepLabel = currentIdentity & ": FindTemplate GetUserPreferenceStringValue"
    BudgetCheck
3113     defaultTemplate = app.GetUserPreferenceStringValue(preference)
3114     If Len(defaultTemplate) > 0 Then
3115         candidate = TryTemplate(defaultTemplate, tried)
3116         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3119             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (the default template)"
3120             FindTemplate = candidate
3121             Exit Function
        End If
    End If
3124     defaultTemplate = ""
3125     On Error Resume Next
    stepLabel = currentIdentity & ": FindTemplate GetDocumentTemplate"
    BudgetCheck
3128     defaultTemplate = app.GetDocumentTemplate(mode, "", 0, 0#, 0#)
3129     Err.Clear
3130     On Error GoTo 0
3131     If Len(tried) > 0 Then tried = tried & "; "
3132     tried = tried & "GetDocumentTemplate"
3133     If Len(defaultTemplate) > 0 Then
3134         candidate = TryTemplate(defaultTemplate, tried)
3135         If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3138             TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (GetDocumentTemplate)"
3139             FindTemplate = candidate
3140             Exit Function
        End If
    End If
    stepLabel = currentIdentity & ": FindTemplate GetUserPreferenceStringValue"
    BudgetCheck
3145     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": FindTemplate GetExecutablePath"
    BudgetCheck
3148     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": FindTemplate GetExtensionName"
    BudgetCheck
3151     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3154     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
3155     roots = folders
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3158     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
3159     For Each folder In Split(folders, ";")
3160         folder = Trim$(CStr(folder))
3161         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3164             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
3165             If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3168                 TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (in a template folder)"
3169                 FindTemplate = candidate
3170                 Exit Function
            End If
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3174             match = fs.BuildPath(folder, "*." & extension)
3175             If Len(tried) > 0 Then tried = tried & "; "
3176             tried = tried & match
    stepLabel = currentIdentity & ": FindTemplate FolderExists"
    BudgetCheck
3179             If fs.FolderExists(folder) Then
3180                 match = Dir$(match)
3181                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": FindTemplate BuildPath"
    BudgetCheck
3184                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
3185                     If Len(candidate) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3188                         TemplateSay kind & " template: " & fs.GetFileName(candidate) & " (in a template folder)"
3189                         FindTemplate = candidate
3190                         Exit Function
                    End If
3192                     match = Dir$()
                Loop
            End If
        End If
    Next folder
    ' Not in the usual places: a recursive, case-insensitive search (depth 8, 20000 entries) of the File Locations folders, every
    ' %ProgramData%\SOLIDWORKS* folder, %ProgramFiles%\SOLIDWORKS Corp and %PUBLIC%; the standard file name wins.
3199     roots = roots & ProgramRoots(fs)
3200     If Len(EnvText("PUBLIC")) > 0 Then roots = roots & ";" & EnvText("PUBLIC")
3201     budget = TEMPLATE_SEARCH_BUDGET
3202     For Each folder In Split(roots, ";")
3203         folder = Trim$(CStr(folder))
3204         If Len(folder) > 0 And Len(hit) = 0 And budget > 0 Then
3205             If Len(tried) > 0 Then tried = tried & "; "
3206             tried = tried & folder & " (and below)"
3207             hit = FindByExt(fs, CStr(folder), extension, filename, 0, budget, firstAny)
        End If
    Next folder
3210     If Len(hit) = 0 Then hit = firstAny
3211     If Len(hit) > 0 Then
    stepLabel = currentIdentity & ": FindTemplate GetFileName"
    BudgetCheck
3214         TemplateSay kind & " template: " & fs.GetFileName(hit) & " (found by searching below the template and SolidWorks folders)"
3215         FindTemplate = hit
3216         Exit Function
    End If
3218     TemplateSay kind & " template: none found (looked in: " & tried & "); trying SolidWorks' own new document"
3219     hit = BuiltInDocument(kind)
3220     If Len(hit) > 0 Then
3221         FindTemplate = hit
3222         Exit Function
    End If
3224     If kind = "part" Then
3225         hit = MadePartTemplate(fs)
3226         If Len(hit) > 0 Then
3227             FindTemplate = hit
3228             Exit Function
        End If
    End If
3231     Err.Raise 5, , "SolidWorks has no " & kind & " template installed: run the SolidWorks installer > Modify and add templates"
End Function

Private Function ProgramRoots(ByVal fs As Object) As String
    ' ";" + every %ProgramData%\SOLIDWORKS* folder and %ProgramFiles%\SOLIDWORKS Corp (where SolidWorks keeps what it ships).
    Dim data As String, sub1 As Object, files As String, list As String
3237     On Error Resume Next
3238     data = EnvText("PROGRAMDATA")
3239     If Len(data) > 0 Then
    stepLabel = currentIdentity & ": ProgramRoots FolderExists"
    BudgetCheck
3242         If fs.FolderExists(data) Then
    stepLabel = currentIdentity & ": ProgramRoots GetFolder"
    BudgetCheck
3245             For Each sub1 In fs.GetFolder(data).SubFolders
    stepLabel = currentIdentity & ": ProgramRoots Name"
    BudgetCheck
3248                 If UCase$(Left$(sub1.Name, 10)) = "SOLIDWORKS" Then list = list & ";" & sub1.Path
            Next sub1
        End If
    End If
3252     files = EnvText("PROGRAMFILES")
3253     If Len(files) > 0 Then list = list & ";" & files & "\SOLIDWORKS Corp"
3254     Err.Clear
3255     ProgramRoots = list
End Function

Private Function FindByExt(ByVal fs As Object, ByVal path As String, ByVal ext As String, ByVal standard As String, ByVal depth As Long, ByRef budget As Long, ByRef firstAny As String) As String
    ' A recursive, case-insensitive search for *.ext (depth 8, a shared budget of entries): the file named standard wins wherever it is; else the first
    ' other one is left in firstAny.
    Dim fileItem As Object, dirItem As Object, hit As String
3262     On Error Resume Next
3263     If depth > 8 Or budget <= 0 Then Exit Function
    stepLabel = currentIdentity & ": FindByExt FolderExists"
    BudgetCheck
3266     If Not fs.FolderExists(path) Then Exit Function
    stepLabel = currentIdentity & ": FindByExt GetFolder"
    BudgetCheck
3269     For Each fileItem In fs.GetFolder(path).Files
3270         budget = budget - 1
    stepLabel = currentIdentity & ": FindByExt GetExtensionName"
    BudgetCheck
3273         If LCase$(fs.GetExtensionName(fileItem.Name)) = LCase$(ext) Then
    stepLabel = currentIdentity & ": FindByExt Name"
    BudgetCheck
3276             If LCase$(fileItem.Name) = LCase$(standard) Then
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3279                 FindByExt = fileItem.Path
3280                 Exit Function
            End If
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3284             If Len(firstAny) = 0 Then firstAny = fileItem.Path
        End If
    Next fileItem
    stepLabel = currentIdentity & ": FindByExt GetFolder"
    BudgetCheck
3289     For Each dirItem In fs.GetFolder(path).SubFolders
3290         budget = budget - 1
    stepLabel = currentIdentity & ": FindByExt Path"
    BudgetCheck
3293         hit = FindByExt(fs, dirItem.Path, ext, standard, depth + 1, budget, firstAny)
3294         If Len(hit) > 0 Then
3295             FindByExt = hit
3296             Exit Function
        End If
3298         If budget <= 0 Then Exit Function
    Next dirItem
End Function

Private Function NewFromTemplate(ByVal template As String) As Object
    ' ISldWorks.NewDocument for a resolved template: a file path, or one of SolidWorks' own built-in new-document calls.
3304     Select Case template
        Case "<NewPart>"
    stepLabel = currentIdentity & ": NewFromTemplate NewPart"
    BudgetCheck
3308             Set NewFromTemplate = app.NewPart()
        Case "<NewAssembly>"
    stepLabel = currentIdentity & ": NewFromTemplate NewAssembly"
    BudgetCheck
3312             Set NewFromTemplate = app.NewAssembly()
        Case "<Empty>"
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3316             Set NewFromTemplate = app.NewDocument("", 0, 0#, 0#)
        Case "<EmptyDrawing>"
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3320             Set NewFromTemplate = app.NewDocument("", 12, 0.2794, 0.4318)
        Case Else
    stepLabel = currentIdentity & ": NewFromTemplate NewDocument"
    BudgetCheck
3324             Set NewFromTemplate = app.NewDocument(template, 0, 0#, 0#)
    End Select
End Function

Private Function BuiltInDocument(ByVal kind As String) As String
    ' No template file anywhere (Default Templates empty and greyed out, 2026-12-01): SolidWorks' own new-document calls, each checked with one test
    ' document that is closed again. "" when none makes a document.
    Dim names As Variant, itemName As Variant, test As Object
3332     Select Case kind
        Case "part"
3334             names = Array("<NewPart>", "<Empty>")
        Case "assembly"
3336             names = Array("<NewAssembly>", "<Empty>")
        Case Else
3338             names = Array("<EmptyDrawing>")
    End Select
3340     For Each itemName In names
3341         Set test = Nothing
3342         On Error Resume Next
3343         Set test = NewFromTemplate(CStr(itemName))
3344         If Err.Number <> 0 Then
3345             TemplateSay kind & " template: " & CStr(itemName) & " gave nothing (" & PrivacyScrub(Err.Description) & ")"
3346             Err.Clear
        End If
3348         On Error GoTo 0
3349         If Not test Is Nothing Then
3350             On Error Resume Next
    stepLabel = currentIdentity & ": BuiltInDocument CloseDoc"
    BudgetCheck
3353             app.CloseDoc test.GetTitle()
3354             Err.Clear
3355             On Error GoTo 0
3356             TemplateSay kind & " template: SolidWorks' own " & CStr(itemName) & " made one test document: used for every recipe"
3357             BuiltInDocument = CStr(itemName)
3358             Exit Function
        End If
    Next itemName
End Function

Private Function MadePartTemplate(ByVal fs As Object) As String
    ' Last route for a part: open a part that ships with SolidWorks read-only, delete every feature after the origin so no body is left, and save it as
    ' FixtureBuilder-Part.prtdot in a template folder under the neutral output root (never under the user's folder).
    Dim source As String, budget As Long, firstAny As String, roots As String, folder As Variant, part As Object, feature As Object
    Dim afterOrigin As Boolean, e As Long, w As Long, outFolder As String, outFile As String, bodies As Variant
3368     On Error Resume Next
3369     budget = 2 * TEMPLATE_SEARCH_BUDGET
3370     roots = ProgramRoots(fs)
3371     For Each folder In Split(roots, ";")
3372         If Len(CStr(folder)) > 0 And Len(firstAny) = 0 Then FindByExt fs, CStr(folder), "sldprt", "", 0, budget, firstAny
    Next folder
3374     source = firstAny
3375     If Len(source) = 0 Then
3376         TemplateSay "part template: no part shipped with SolidWorks was found to make a template from"
3377         Exit Function
    End If
    stepLabel = currentIdentity & ": MadePartTemplate OpenDoc6"
    BudgetCheck
3381     Set part = app.OpenDoc6(source, swDocPART, 3, "", e, w)
3382     If part Is Nothing Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3385         TemplateSay "part template: could not open " & fs.GetFileName(source) & " (error " & CStr(e) & ")"
3386         Exit Function
    End If
    stepLabel = currentIdentity & ": MadePartTemplate ClearSelection2"
    BudgetCheck
3390     part.ClearSelection2 True
    stepLabel = currentIdentity & ": MadePartTemplate FirstFeature"
    BudgetCheck
3393     Set feature = part.FirstFeature()
3394     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": MadePartTemplate Select2" & " " & apiInputs & " " & callInputs
    BudgetCheck
3397         If afterOrigin Then feature.Select2 True, -1
    stepLabel = currentIdentity & ": MadePartTemplate GetTypeName2"
    BudgetCheck
3400         If feature.GetTypeName2() = "OriginProfileFeature" Then afterOrigin = True
    stepLabel = currentIdentity & ": MadePartTemplate GetNextFeature"
    BudgetCheck
3403         Set feature = feature.GetNextFeature()
    Loop
    stepLabel = currentIdentity & ": MadePartTemplate DeleteSelection2"
    BudgetCheck
3407     If Not part.Extension.DeleteSelection2(3) Then part.EditDelete
3408     Err.Clear
    stepLabel = currentIdentity & ": MadePartTemplate ForceRebuild3"
    BudgetCheck
3411     part.ForceRebuild3 False
    stepLabel = currentIdentity & ": MadePartTemplate GetBodies2"
    BudgetCheck
3414     bodies = part.GetBodies2(0, False)
3415     If Not IsEmpty(bodies) Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3418         TemplateSay "part template: " & fs.GetFileName(source) & " still has a body after its features were deleted; not used"
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3421         app.CloseDoc part.GetTitle()
3422         Exit Function
    End If
3424     outFolder = templateRoot & "\template"
3425     If Len(templateRoot) = 0 Or Len(PersonalWhy(outFolder, True)) > 0 Then
3426         TemplateSay "part template: no neutral folder to save the made template in"
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3429         app.CloseDoc part.GetTitle()
3430         Exit Function
    End If
3432     EnsureFolder fs, outFolder
3433     outFile = outFolder & "\FixtureBuilder-Part.prtdot"
    stepLabel = currentIdentity & ": MadePartTemplate SaveAs"
    BudgetCheck
3436     If Not part.Extension.SaveAs(outFile, 0, 1, Nothing, e, w) Then outFile = ""
    stepLabel = currentIdentity & ": MadePartTemplate CloseDoc"
    BudgetCheck
3439     app.CloseDoc part.GetTitle()
3440     Err.Clear
    stepLabel = currentIdentity & ": MadePartTemplate FileExists"
    BudgetCheck
3443     If Len(outFile) > 0 And fs.FileExists(outFile) Then
    stepLabel = currentIdentity & ": MadePartTemplate GetFileName"
    BudgetCheck
3446         TemplateSay "part template: made FixtureBuilder-Part.prtdot from " & fs.GetFileName(source) & " (features deleted, no body)"
3447         MadePartTemplate = outFile
    Else
3449         TemplateSay "part template: saving the made template failed (error " & CStr(e) & ")"
    End If
End Function

Private Function PreflightOutput(ByVal fs As Object, ByVal target As String) As String
    ' Before the run folder is made: the neutral output folder must be writable. "" when it is, else the message that stops the run once, with the fix.
    Dim failure As String, number As Long, channel As Integer
3456     On Error Resume Next
3457     EnsureFolder fs, target
3458     If Err.Number = 0 Then
3459         channel = FreeFile
3460         Open target & "\.fixture-write-test" For Output As #channel
3461         Print #channel, "x"
3462         Close #channel
    stepLabel = currentIdentity & ": PreflightOutput DeleteFile"
    BudgetCheck
3465         If Err.Number = 0 Then fs.DeleteFile target & "\.fixture-write-test", True
    End If
3467     If Err.Number <> 0 Then
3468         number = Err.Number
3469         failure = PrivacyScrub(Err.Description)
3470         Err.Clear
3471         PreflightOutput = "The output folder cannot be written (" & failure & ", error " & Hex$(number) & "). Fix: choose a folder this Windows account can write to " & _
            "(the launcher's settings, or OUTPUT_FOLDER at the top of the macro), but not one in your user profile or OneDrive. Nothing was built."
    End If
3474     Err.Clear
End Function

Private Function PreflightWritable(ByVal fs As Object, ByVal folder As String) As String
    ' "" when one small file can be made and deleted in folder, else "error <hex number> <text>".
    Dim channel As Integer
3480     On Error Resume Next
3481     channel = FreeFile
3482     Open folder & "\.fixture-write-test" For Output As #channel
3483     Print #channel, "x"
3484     Close #channel
    stepLabel = currentIdentity & ": PreflightWritable DeleteFile"
    BudgetCheck
3487     If Err.Number = 0 Then fs.DeleteFile folder & "\.fixture-write-test", True
3488     If Err.Number <> 0 Then PreflightWritable = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3489     Err.Clear
End Function

Private Sub PreflightSay(ByVal folder As String, ByVal itemName As String, ByVal failure As String)
    ' One `preflight` log line: ok, or the error with its number in hex.
3494     AppendLog folder, "preflight", "preflight", 0, 0, "preflight: " & itemName & ": " & IIf(Len(failure) = 0, "ok", failure)
End Sub

Private Sub PreflightRun(ByVal folder As String, ByVal kinds As String)
    ' The short check before the first recipe (about 5 s), one log line each: the templates resolve, one throw-away part is made and closed without
    ' saving, STEP AP214 is set, the output folder and the Desktop are writable. Anything wrong is logged and the recipes still run: a precondition that
    ' would fail every recipe (no template at all, an output folder that cannot be written) has already stopped the run.
    Dim kind As Variant, failure As String, test As Object, fs As Object, desk As String, why As String
3502     Set fs = CreateObject("Scripting.FileSystemObject")
3503     For Each kind In Array("part", "assembly", "drawing")
3504         If InStr(kinds, CStr(kind)) > 0 Then
3505             failure = ""
3506             On Error Resume Next
3507             ResolveTemplate CStr(kind)
3508             If Err.Number <> 0 Then failure = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3509             Err.Clear
3510             On Error GoTo 0
3511             PreflightSay folder, CStr(kind) & " template", failure
        End If
    Next kind
3514     If InStr(kinds, "part") > 0 Then
3515         failure = ""
3516         On Error Resume Next
3517         Set test = NewFromTemplate(ResolveTemplate("part"))
3518         If Err.Number = 0 And test Is Nothing Then Err.Raise 5, , "no part was made"
    stepLabel = currentIdentity & ": PreflightRun CloseDoc"
    BudgetCheck
3521         If Err.Number = 0 Then app.CloseDoc test.GetTitle()
3522         If Err.Number <> 0 Then failure = "error " & Hex$(Err.Number) & " " & PrivacyScrub(Err.Description)
3523         Err.Clear
3524         On Error GoTo 0
3525         PreflightSay folder, "throw-away part", failure
    End If
3527     If InStr(kinds, "part") > 0 Or InStr(kinds, "assembly") > 0 Then
3528         failure = ""
    stepLabel = currentIdentity & ": PreflightRun GetUserPreferenceIntegerValue"
    BudgetCheck
3531         If app.GetUserPreferenceIntegerValue(78) <> 214 Then failure = "error 5 STEP AP214 is not set"
3532         PreflightSay folder, "STEP AP214", failure
    End If
3534     PreflightSay folder, "output folder", PreflightWritable(fs, folder)
3535     desk = DesktopFolder(why)
3536     If Len(desk) = 0 Then
3537         PreflightSay folder, "Desktop", "error 5 no Desktop folder: the zip will stay in the output folder"
    ElseIf Not fs.FolderExists(desk) Then
3539         PreflightSay folder, "Desktop", "error 5 the Desktop folder is missing: the zip will stay in the output folder"
    Else
3541         PreflightSay folder, "Desktop", PreflightWritable(fs, desk)
    End If
End Sub

Private Sub Require(ByVal value As Object, ByVal message As String)
3546     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
    BudgetCheck
3553     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
3554     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
3555     ExportGuard path
3556     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
3561     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
    BudgetCheck
3564     ext = LCase$(fs.GetExtensionName(path))
3565     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
    BudgetCheck
3568     If Not fs.FileExists(path) Then Exit Sub
3569     On Error Resume Next
3570     If ext = "dxf" Then
3571         text = SweepRead(path)
3572         If Err.Number = 0 Then
3573             cleaned = PrivacyScrub(text)
3574             If cleaned <> text Then SweepWrite path, cleaned
        End If
    Else
3577         problem = PdfGuard(path)
    End If
3579     If Err.Number <> 0 Then
3580         problem = "could not be checked"
3581         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
3583     Err.Clear
3584     On Error GoTo 0
3585     If Len(problem) > 0 Then
3586         If ext = "pdf" Then
3587             privateKept = True
3588             pdfPrivateReason = problem
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
    BudgetCheck
3591             NameHold fs.GetFileName(path), problem
3592             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & problem & "; held for the final privacy decision"
3593             Exit Sub
        End If
3595         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
3596         stepLabel = currentIdentity & ": pdf privacy check"
3597         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Sub NameHold(ByVal leaf As String, ByVal reason As String, Optional ByVal rawNames As String = "")
3602     If nameHolds Is Nothing Then Set nameHolds = CreateObject("Scripting.Dictionary")
3603     If nameHolds.Exists(leaf) Then
3604         If InStr(CStr(nameHolds(leaf)), reason) = 0 Then nameHolds(leaf) = CStr(nameHolds(leaf)) & "; " & reason
    Else
3606         nameHolds(leaf) = reason
    End If
3608     If nameFound Is Nothing Then Set nameFound = CreateObject("Scripting.Dictionary")
3609     If Len(rawNames) = 0 Then rawNames = NameValues(reason)
3610     If nameFound.Exists(leaf) Then
3611         If Len(rawNames) > 0 And InStr(CStr(nameFound(leaf)), rawNames) = 0 Then nameFound(leaf) = CStr(nameFound(leaf)) & IIf(Len(CStr(nameFound(leaf))) > 0, ", ", "") & rawNames
    Else
3613         nameFound(leaf) = rawNames
    End If
End Sub

Private Function PersonalNameList(ByVal path As String) As String
    Dim regex As Object, item As Object, words As Variant, word As Variant, result As String, data As String
3619     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PersonalNameList Global"
    BudgetCheck
3622     regex.Global = True
    stepLabel = currentIdentity & ": PersonalNameList IgnoreCase"
    BudgetCheck
3625     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PersonalNameList Pattern"
    BudgetCheck
3628     regex.Pattern = "(^|[\\/])Users[\\/]([^\\/]+)"
    stepLabel = currentIdentity & ": PersonalNameList Execute"
    BudgetCheck
3631     For Each item In regex.Execute(path)
    stepLabel = currentIdentity & ": PersonalNameList SubMatches"
    BudgetCheck
3634         word = CStr(item.SubMatches(1))
3635         If InStr("|public|default|all users|shared|", "|" & LCase$(CStr(word)) & "|") = 0 Then result = CStr(word)
    Next item
3637     data = AsciiLower(BytesAsLatin1(path, "utf-8"))
3638     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3639     For Each word In words
3640         If Len(CStr(word)) > 0 Then
3641             If NeedleInBytes(data, AsciiLower(BytesAsLatin1(CStr(word), "utf-8")), False, NameInsideComponents(LCase$(CStr(word)))) Then
3642                 If InStr(1, result, CStr(word), vbTextCompare) = 0 Then result = result & IIf(Len(result) > 0, ", ", "") & CStr(word)
            End If
        End If
    Next word
3646     PersonalNameList = result
End Function

Private Function NameValues(ByVal reason As String) As String
    Dim words As Variant, kinds As Variant, k As Long, result As String, seen As Object
3651     Set seen = CreateObject("Scripting.Dictionary")
3652     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3653     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
3654     For k = 0 To 4
3655         If Len(CStr(words(k))) > 0 And InStr(reason, CStr(kinds(k))) > 0 Then
3656             If Not seen.Exists(CStr(words(k))) Then
3657                 seen.Add CStr(words(k)), True
3658                 If Len(result) > 0 Then result = result & ", "
3659                 result = result & CStr(words(k))
            End If
        End If
    Next k
3663     NameValues = result
End Function

Private Function PlainPlace(ByVal reason As String) As String
    Dim note As Variant, parts As Variant, where As String, kinds As String, place As String
    Dim labels As String, joined As String, values As Variant, k As Long, result As String, seen As Object
3669     Set seen = CreateObject("Scripting.Dictionary")
3670     For Each note In Split(reason, "; ")
3671         parts = Split(CStr(note), " held ", 2)
3672         where = parts(0): kinds = ""
3673         If UBound(parts) > 0 Then kinds = " / " & parts(1) & " / "
3674         Select Case where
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
3685         labels = ""
3686         If InStr(kinds, " / user name / ") > 0 Then labels = labels & "|your name"
3687         If InStr(kinds, " / profile folder / ") > 0 Then labels = labels & "|your profile folder name"
3688         If InStr(kinds, " / computer name / ") > 0 Then labels = labels & "|computer name"
3689         If InStr(kinds, " / domain / ") > 0 Then labels = labels & "|domain name"
3690         If InStr(kinds, " / logon server / ") > 0 Then labels = labels & "|logon server name"
3691         joined = ""
3692         If Len(labels) > 0 Then
3693             values = Split(Mid$(labels, 2), "|")
3694             For k = 0 To UBound(values)
3695                 If k > 0 Then
3696                     If k = UBound(values) Then
3697                         joined = joined & " and "
                    Else
3699                         joined = joined & ", "
                    End If
                End If
3702                 joined = joined & values(k)
            Next k
        End If
3705         If Len(joined) > 0 And joined <> "your name" Then place = place & ": " & joined
    stepLabel = currentIdentity & ": PlainPlace Exists"
    BudgetCheck
3708         If Not seen.Exists(place) Then
    stepLabel = currentIdentity & ": PlainPlace Add"
    BudgetCheck
3711             seen.Add place, True
3712             If Len(result) > 0 Then result = result & "; "
3713             result = result & place
        End If
    Next note
3716     PlainPlace = result
End Function

Private Sub NameFinish(ByVal folder As String)
    Dim tail As String, rowPos As Long, mitigationPos As Long, activeCount As Long, rowAllowed As Boolean
    Dim fs As Object, key As Variant, listing As String, count As Long, answer As Long, regex As Object, rows As Object, row As Object, leafRx As Object, leaf As Object, held As Boolean, prefix As String, updated As String, target As String, reason As String, destination As String, number As Long, moves As Object, movedKey As Variant
3722     Set fs = CreateObject("Scripting.FileSystemObject")
3723     namesAllowed = False
3724     If nameHolds Is Nothing Then Exit Sub
3725     For Each key In nameHolds.Keys
3726         If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then
3727             activeCount = activeCount + 1
3728             If Len(CStr(nameFound(key))) > 0 Then
3729                 count = count + 1
3730                 If count <= 15 Then listing = listing & CStr(key) & ": " & CStr(nameFound(key)) & " (" & PlainPlace(CStr(nameHolds(key))) & ")" & vbCrLf
            End If
        End If
    Next key
3734     If activeCount = 0 Then Exit Sub
3735     If count > 15 Then listing = listing & "+" & CStr(count - 15) & " more" & vbCrLf
    ' This one window deliberately displays names. No name list goes through a log or result writer.
3737     If count > 0 And Not IsUnattended() Then answer = CreateObject("WScript.Shell").Popup("These files still contain your name as SolidWorks wrote it:" & vbCrLf & listing & vbCrLf & "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload." & vbCrLf & "Cancel: keep them out of the zip, in the -private folder next to it (not deleted).", 120, "SolidWorks fixtures", vbOKCancel + vbDefaultButton2 + vbInformation)
3738     If answer = -1 Then AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: no answer in 120 s, kept private"
3739     namesAllowed = (answer = vbOK)
3740     listing = ""
3741     For Each key In nameHolds.Keys
3742         If fs.FileExists(fs.BuildPath(folder, CStr(key))) And Len(CStr(nameFound(key))) > 0 Then listing = listing & IIf(Len(listing) > 0, ", ", "") & CStr(key)
    Next key
3744     If count > 0 Then
3745         If namesAllowed Then
3746             AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: allowed for " & CStr(count) & " file(s); " & listing
        Else
3748             AppendLog folder, "setup", "name opt-in", 0, 0, "not allowed, " & CStr(count) & " file(s) kept private; " & listing
        End If
    End If
3751     Set regex = CreateObject("VBScript.RegExp")
3752     regex.Global = True
3753     regex.Pattern = "\{""id"":""([^""]+)"",""status"":""ok"",""error"":""[^""]*"",""files"":\[[^\]]*\]"
3754     Set rows = regex.Execute(resultRows)
3755     Set leafRx = CreateObject("VBScript.RegExp")
3756     leafRx.Global = True
3757     leafRx.Pattern = """([^""]+)"""
3758     For Each row In rows
3759         prefix = row.Value
3760         listing = Mid$(prefix, InStr(prefix, """files"":") + 8)
3761         held = False
3762         rowAllowed = namesAllowed
3763         reason = ""
3764         For Each leaf In leafRx.Execute(listing)
3765             key = CStr(leaf.SubMatches(0))
3766             If nameHolds.Exists(key) Then
3767                 held = True
3768                 If InStr(reason, CStr(nameHolds(key))) = 0 Then reason = reason & IIf(Len(reason) > 0, "; ", "") & CStr(nameHolds(key))
3769                 If Len(CStr(nameFound(key))) = 0 Then rowAllowed = False
            End If
        Next leaf
3772         If held Then
3773             If rowAllowed Then
3774                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept as written: the volunteer allowed their name (pdf " & reason & ")"
3775                 RecordMitigation "name-allowed", False, True
3776                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "mitigations: name-allowed=1"
3777                 rowPos = InStr(resultRows, prefix)
3778                 mitigationPos = InStr(rowPos + Len(prefix), resultRows, """mitigations"":{") + Len("""mitigations"":{")
3779                 If mitigationPos > Len("""mitigations"":{") Then
3780                     tail = Mid$(resultRows, mitigationPos)
3781                     resultRows = Left$(resultRows, mitigationPos - 1) & """name-allowed"":{""count"":1}" & IIf(Left$(tail, 1) = "}", "", ",") & tail
                End If
            Else
3784                 On Error GoTo MoveFailed
3785                 Set moves = Nothing
3786                 target = folder & "-private"
3787                 If Not fs.FolderExists(target) Then fs.CreateFolder target
3788                 Set moves = CreateObject("Scripting.Dictionary")
3789                 updated = prefix
3790                 For Each leaf In leafRx.Execute(listing)
3791                     key = CStr(leaf.SubMatches(0))
3792                     destination = fs.BuildPath(target, CStr(key))
3793                     number = 2
3794                     Do While fs.FileExists(destination)
3795                         destination = fs.BuildPath(target, fs.GetBaseName(CStr(key)) & " (" & CStr(number) & ")." & fs.GetExtensionName(CStr(key)))
3796                         number = number + 1
                    Loop
3798                     fs.MoveFile fs.BuildPath(folder, CStr(key)), destination
3799                     moves.Add CStr(key), destination
3800                     updated = Replace(updated, Quote(CStr(key)), Quote(fs.GetFileName(destination) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"))
                Next leaf
3802                 updated = Replace(updated, "{""id"":", "{""private"":true,""id"":")
3803                 resultRows = Replace(resultRows, prefix, updated)
3804                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept private: the pdf " & reason & "; moved to " & fs.GetFileName(target) & "; not in the zip and not published"
3805                 NamePrivateCount CStr(row.SubMatches(0))
            End If
        End If
NameNextRow:
3809         On Error GoTo 0
    Next row
3811     For Each key In nameHolds.Keys
3812         If Not namesAllowed Or Len(CStr(nameFound(key))) = 0 Then
3813             If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & CStr(key)
        End If
    Next key
3816     resultRows = Replace(resultRows, """name_opt_in"":false", """name_opt_in"":" & IIf(namesAllowed, "true", "false"))
3817     WriteUtf8 fs.BuildPath(folder, "results.json"), "[" & resultRows & "]"
3818     Exit Sub
MoveFailed:
3820     reason = Err.Description
3821     On Error Resume Next
3822     If Not moves Is Nothing Then
3823         For Each movedKey In moves.Keys
3824             fs.MoveFile CStr(moves(movedKey)), fs.BuildPath(folder, CStr(movedKey))
        Next movedKey
    End If
3827     On Error GoTo 0
3828     updated = Left$(prefix, InStr(prefix, Quote("files") & ":") + Len(Quote("files") & ":") - 1) & listing
3829     updated = Replace(updated, Quote("status") & ":" & Quote("ok"), Quote("status") & ":" & Quote("failed"))
3830     updated = Replace(updated, Quote("error") & ":" & Quote(""), Quote("error") & ":" & Quote("kept in place, not zipped: could not move to the -private folder (" & reason & ")"))
3831     resultRows = Replace(resultRows, prefix, updated)
3832     tail = NameCleanupFailed(fs, folder, listing, leafRx)
3833     If Len(tail) = 0 Then tail = "private move failed"
3834     If Len(tail) > 0 Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & tail
3835     Err.Clear
3836     Resume NameNextRow
End Sub

Private Function NameCleanupFailed(ByVal fs As Object, ByVal folder As String, ByVal listing As String, ByVal leafRx As Object) As String
    Dim leaf As Object, key As String, failed As String
3841     On Error Resume Next
3842     For Each leaf In leafRx.Execute(listing)
3843         key = CStr(leaf.SubMatches(0))
3844         If fs.FileExists(fs.BuildPath(folder, key)) Then failed = failed & IIf(Len(failed) > 0, ", ", "") & key
3845         If Err.Number <> 0 Then
3846             failed = failed & IIf(Len(failed) > 0, ", ", "") & key
3847             Err.Clear
        End If
    Next leaf
3850     NameCleanupFailed = failed
End Function

Private Function PdfBigEndianHit(ByVal data As String, ByVal word As String, ByVal wholeWord As Boolean) As Boolean
    ' Swap only the short needle, not millions of file bytes; the zero byte belongs to the preceding BE character.
    Dim little As String, needle As String, i As Long, pos As Long, before As String, after As String
3856     little = BytesAsLatin1(word, "unicode")
3857     For i = 1 To Len(little) - 1 Step 2
3858         needle = needle & Mid$(little, i + 1, 1) & Mid$(little, i, 1)
    Next i
3860     needle = AsciiLower(needle)
3861     If Len(needle) = 0 Then Exit Function
3862     pos = InStr(1, data, needle, vbBinaryCompare)
3863     Do While pos > 0
3864         before = ""
3865         after = ""
3866         If pos > 2 Then
3867             If Mid$(data, pos - 2, 1) = ChrW(0) Then before = Mid$(data, pos - 1, 1)
        End If
3869         If pos + Len(needle) < Len(data) Then
3870             If Mid$(data, pos + Len(needle), 1) = ChrW(0) Then after = Mid$(data, pos + Len(needle) + 1, 1)
        End If
3872         If wholeWord Then
3873             If Not IsAsciiAlnum(before) And Not IsAsciiAlnum(after) Then PdfBigEndianHit = True: Exit Function
        Else
3875             If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then PdfBigEndianHit = True: Exit Function
        End If
3877         pos = InStr(pos + 1, data, needle, vbBinaryCompare)
    Loop
End Function

Private Function PdfKind(ByVal data As String) As String
    Dim words As Variant, kinds As Variant, k As Long, word As String, f As Variant, scan As String
3883     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
3884     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
3885     scan = AsciiLower(data)
3886     For k = 0 To 4
3887         word = CStr(words(k))
3888         If Len(word) > 0 Then
3889             For Each f In Array(word, LCase$(word), UCase$(word))
3890                 If NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "utf-8")), False, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "unicode")), True, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(AnsiAsLatin1(CStr(f))), False, NameInsideComponents(LCase$(word))) Or PdfBigEndianHit(scan, CStr(f), NameInsideComponents(LCase$(word))) Then
3891                     If InStr(PdfKind, CStr(kinds(k))) = 0 Then PdfKind = PdfKind & IIf(Len(PdfKind) > 0, " / ", "") & CStr(kinds(k))
3892                     Exit For
                End If
            Next f
        End If
    Next k
End Function

Private Function PdfXmpDecoded(ByVal value As String, ByRef invalid As Boolean) As String
    Dim i As Long, finish As Long, token As String, digits As String, result As String, ch As String
    Dim code As Double, radix As Long, digit As Long, k As Long, wide As String
3902     invalid = False
3903     i = 1
3904     Do While i <= Len(value)
3905         ch = Mid$(value, i, 1)
3906         If ch = "&" Then
3907             finish = InStr(i + 1, value, ";")
3908             If finish = 0 Then GoTo InvalidReference
3909             token = Mid$(value, i + 1, finish - i - 1)
3910             Select Case token
                Case "amp": ch = "&"
                Case "lt": ch = "<"
                Case "gt": ch = ">"
                Case "quot": ch = ChrW(34)
                Case "apos": ch = "'"
                Case Else
3917                     radix = 10
3918                     If Left$(token, 1) <> "#" Then GoTo InvalidReference
3919                     digits = Mid$(token, 2)
3920                     If Left$(digits, 1) = "x" Then radix = 16: digits = Mid$(digits, 2)
3921                     If Len(digits) = 0 Then GoTo InvalidReference
3922                     code = 0
3923                     For k = 1 To Len(digits)
3924                         digit = InStr(1, "0123456789abcdef", LCase$(Mid$(digits, k, 1)), vbBinaryCompare) - 1
3925                         If digit < 0 Or digit >= radix Then GoTo InvalidReference
3926                         code = code * radix + digit
3927                         If code > 1114111 Then GoTo InvalidReference
                    Next k
3929                     If Not (code = 9 Or code = 10 Or code = 13 Or (code >= 32 And code <= 55295) Or (code >= 57344 And code <= 65533) Or code >= 65536) Then GoTo InvalidReference
3930                     If code < 65536 Then
3931                         wide = ChrW(IIf(code > 32767, code - 65536, code))
                    Else
3933                         code = code - 65536
3934                         wide = ChrW(55296 + Int(code / 1024) - 65536) & ChrW(56320 + (CLng(code) Mod 1024) - 65536)
                    End If
3936                     ch = BytesAsLatin1(wide, "utf-8")
            End Select
3938             i = finish
        End If
3940         result = result & ch
3941         i = i + 1
    Loop
3943     PdfXmpDecoded = result
3944     Exit Function
InvalidReference:
3946     invalid = True
End Function

Private Function PdfDecoded(ByVal value As String) As String
    Dim i As Long, c As String, result As String, digits As String, code As Long, k As Long
3951     i = 2
3952     Do While i < Len(value)
3953         c = Mid$(value, i, 1)
3954         If Left$(value, 1) = "<" Then
3955             If InStr("0123456789abcdefABCDEF", c) > 0 Then digits = digits & c
        ElseIf c = "\" Then
3957             i = i + 1
3958             c = Mid$(value, i, 1)
3959             If c >= "0" And c <= "7" Then
3960                 code = 0
3961                 k = 0
3962                 Do While i < Len(value) And k < 3
3963                     c = Mid$(value, i, 1)
3964                     If c < "0" Or c > "7" Then Exit Do
3965                     code = code * 8 + CLng(c)
3966                     i = i + 1
3967                     k = k + 1
                Loop
3969                 result = result & ChrW(code And 255)
3970                 i = i - 1
            Else
3972                 If c = vbCr Or c = vbLf Then
3973                     If c = vbCr And Mid$(value, i + 1, 1) = vbLf Then i = i + 1
                Else
3975                     If c = "n" Then c = vbLf
3976                     If c = "r" Then c = vbCr
3977                     If c = "t" Then c = vbTab
3978                     If c = "b" Then c = ChrW(8)
3979                     If c = "f" Then c = ChrW(12)
3980                     result = result & c
                End If
            End If
        Else
3984             result = result & c
        End If
3986         i = i + 1
    Loop
3988     If Left$(value, 1) = "<" Then
3989         If Len(digits) Mod 2 = 1 Then digits = digits & "0"
3990         For i = 1 To Len(digits) Step 2
3991             result = result & ChrW(CLng("&H" & Mid$(digits, i, 2)))
        Next i
    End If
3994     If Left$(result, 2) = ChrW(254) & ChrW(255) Then
3995         digits = ""
3996         For i = 3 To Len(result) - 1 Step 2
3997             digits = digits & Mid$(result, i + 1, 1) & Mid$(result, i, 1)
        Next i
3999         result = digits
    End If
4001     PdfDecoded = result
End Function

Private Function PdfInStream(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, finish As Long
4006     start = InStrRev(Left$(data, pos), "stream" & vbLf)
4007     If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
4008     Do While start > 1
4009         If Not IsAsciiAlnum(Mid$(data, start - 1, 1)) Then Exit Do
4010         finish = start - 1
4011         start = InStrRev(Left$(data, finish), "stream" & vbLf)
4012         If start = 0 Then start = InStrRev(Left$(data, finish), "stream" & vbCr)
    Loop
4014     If start > 0 Then
4015         finish = InStr(start, data, "endstream")
4016         PdfInStream = (finish = 0 Or pos < finish)
    End If
End Function

Private Function PdfNameDecoded(ByVal itemName As String) As String
    ' Decodes #xx escapes in a PDF name; the invalid-hex form keeps its # so it never matches a known key.
    Dim i As Long, result As String, code As String
4023     i = 1
4024     Do While i <= Len(itemName)
4025         code = Mid$(itemName, i + 1, 2)
4026         If Mid$(itemName, i, 1) = "#" And code Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
4027             result = result & ChrW(CLng("&H" & code))
4028             i = i + 3
        Else
4030             result = result & Mid$(itemName, i, 1)
4031             i = i + 1
        End If
    Loop
4034     PdfNameDecoded = result
End Function

Private Function PdfLiteralEnd(ByVal data As String, ByVal start As Long, ByVal limit As Long) As Long
    ' 1-based position of the ")" that closes the literal string opened at start (nested parentheses counted, backslash escapes skipped); 0 when it never closes.
    Dim depth As Long, i As Long, c As String
4040     i = start
4041     Do While i <= limit
4042         c = Mid$(data, i, 1)
4043         If c = "\" Then
4044             i = i + 1
        ElseIf c = "(" Then
4046             depth = depth + 1
        ElseIf c = ")" Then
4048             depth = depth - 1
4049             If depth = 0 Then PdfLiteralEnd = i: Exit Function
        End If
4051         i = i + 1
    Loop
End Function

Private Function PdfDictionaryBefore(ByVal data As String, ByVal keyword As Long) As String
    ' The dictionary (nested ones included) that ends just before the "stream" keyword at keyword; "" when none does.
    Dim head As String, depth As Long, i As Long, pair As String
4058     head = RTrim$(Left$(data, keyword - 1))
4059     If Right$(head, 2) <> ">>" Then Exit Function
4060     depth = 1
4061     i = Len(head) - 2
4062     Do While i > 1 And depth > 0
4063         pair = Mid$(head, i - 1, 2)
4064         If pair = ">>" Then depth = depth + 1: i = i - 1
4065         If pair = "<<" Then depth = depth - 1: i = i - 1
4066         If depth > 0 Then i = i - 1
    Loop
4068     If depth <> 0 Then Exit Function
4069     PdfDictionaryBefore = Mid$(head, i)
End Function

Private Function PdfPlainMetadata(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, head As String, regex As Object
4074     If Not PdfInStream(data, pos) Then Exit Function
4075     start = InStrRev(Left$(data, pos), "stream")
4076     head = PdfDictionaryBefore(data, start)
4077     If Len(head) = 0 Then Exit Function
4078     head = PdfNameDecoded(head)
4079     Set regex = CreateObject("VBScript.RegExp")
4080     regex.Pattern = "/Type\s*/Metadata\b"
4081     If Not regex.Test(head) Then Exit Function
4082     regex.Pattern = "/Filter\b"
4083     If regex.Test(head) Then Exit Function
4084     PdfPlainMetadata = True
End Function

Private Function PdfClass(ByVal dictionary As String) As String
    ' "/Type /Page /Filter /FlateDecode" of a dictionary: only names from a short list of structural ones are ever written (any other is "/other"), never a value.
    Dim regex As Object, found As Object, typeName As String, filterName As String
4090     dictionary = PdfNameDecoded(dictionary)
4091     Set regex = CreateObject("VBScript.RegExp")
4092     regex.Pattern = "/Type\s*/([A-Za-z0-9]+)"
4093     Set found = regex.Execute(dictionary)
4094     If found.Count = 0 Then
4095         typeName = "no /Type"
    Else
4097         typeName = CStr(found(0).SubMatches(0))
4098         If InStr("|Metadata|ObjStm|XObject|Page|Pages|Catalog|Font|FontDescriptor|XRef|Annot|ExtGState|Pattern|Group|", "|" & typeName & "|") = 0 Then typeName = "other"
4099         typeName = "/Type /" & typeName
    End If
4101     regex.Pattern = "/Filter\s*\[?\s*/([A-Za-z0-9]+)"
4102     Set found = regex.Execute(dictionary)
4103     If found.Count = 0 Then
4104         filterName = "no /Filter"
    Else
4106         filterName = CStr(found(0).SubMatches(0))
4107         If InStr("|FlateDecode|ASCIIHexDecode|ASCII85Decode|LZWDecode|DCTDecode|", "|" & filterName & "|") = 0 Then filterName = "other"
4108         filterName = "/Filter /" & filterName
    End If
4110     PdfClass = typeName & " " & filterName
End Function

Private Function PdfSpot(ByVal data As String, ByVal pos As Long) As String
    ' Where a hit is, without the hit: its byte offset, and the object holding it (a stream: its dictionary's /Type and /Filter; a plain object: its /Type and /Filter;
    ' else the header, a cross-reference table or the trailer).
    Dim start As Long, dictionary As String, regex As Object, found As Object, last As Long, closeAt As Long, objectEnd As Long
4117     PdfSpot = IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "byte " & CStr(pos - 1) & " of " & CStr(Len(data))
4118     If Len(pdfSpotScope) > 0 Then Exit Function
4119     If PdfInStream(data, pos) Then
4120         start = InStrRev(Left$(data, pos), "stream" & vbLf)
4121         If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
4122         If start = 0 Then
4123             PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
        Else
4125             dictionary = PdfDictionaryBefore(data, start)
4126             If Len(dictionary) = 0 Then
4127                 PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
            Else
4129                 PdfSpot = PdfSpot & ", in a stream, " & PdfClass(dictionary)
            End If
        End If
4132         Exit Function
    End If
4134     Set regex = CreateObject("VBScript.RegExp")
4135     regex.Global = True
4136     regex.Pattern = "\b\d+\s+\d+\s+obj\b"
4137     Set found = regex.Execute(Left$(data, pos))
4138     If found.Count = 0 Then
4139         PdfSpot = PdfSpot & ", before the first object (the header)"
4140         Exit Function
    End If
4142     last = found(found.Count - 1).FirstIndex + found(found.Count - 1).Length + 1
4143     closeAt = InStr(last, data, "endobj")
4144     If closeAt > 0 And closeAt < pos Then
4145         PdfSpot = PdfSpot & ", between objects (the cross-reference table or the trailer)"
4146         Exit Function
    End If
4148     objectEnd = last + 4096
4149     If closeAt > 0 And closeAt < objectEnd Then objectEnd = closeAt
4150     PdfSpot = PdfSpot & ", in an object, " & PdfClass(Mid$(data, last, objectEnd - last))
End Function

Private Function PdfKindRegion(ByVal data As String) As Long
    ' The 1-based position where the first name PdfKind finds in data ends: found by 768-byte window, then by halving the window (1 when none does or the data is over 256 KB).
    Dim start As Long, windowText As String, low As Long, high As Long, middle As Long
4156     PdfKindRegion = 1
4157     If Len(data) > 262144 Then Exit Function
4158     For start = 1 To Len(data) Step 512
4159         windowText = Mid$(data, start, 768)
4160         If Len(PdfKind(windowText)) > 0 Then
4161             low = 1
4162             high = Len(windowText)
4163             Do While low < high
4164                 middle = (low + high) \ 2
4165                 If Len(PdfKind(Left$(windowText, middle))) > 0 Then
4166                     high = middle
                Else
4168                     low = middle + 1
                End If
            Loop
4171             PdfKindRegion = start + low - 1
4172             Exit Function
        End If
    Next start
End Function

Private Sub PdfAddSpot(ByVal kind As String, ByVal data As String, ByVal pos As Long)
    ' Remember an unexplained ("elsewhere") hit: its kind and where it is. PdfLogSpots writes them once the decode helper has run, so each line says the helper's real status.
4179     pdfSpots = pdfSpots & kind & "|" & PdfSpot(data, pos) & vbLf
End Sub

Private Sub PdfLogSpots()
    Dim entry As Variant, cut As Long
4184     For Each entry In Split(pdfSpots, vbLf)
4185         If Len(CStr(entry)) > 0 Then
4186             cut = InStr(CStr(entry), "|")
4187             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at " & Mid$(CStr(entry), cut + 1) & " held " & Left$(CStr(entry), cut - 1) & "; decode helper " & scanHelperStatus
        End If
    Next entry
4190     pdfSpots = ""
End Sub

Private Function PdfPlan(ByVal data As String, ByRef cleaned As String, ByRef unsafe As Boolean) As String
    Dim outside As String, fieldStack As Collection, allowed As Boolean, invalidReference As Boolean, decodedKind As String
    Dim streamSpans As Object, streamAt As Long, skipTo As Long, literalEnd As Long, literalLimit As Long, inRaw As Boolean, keyName As String
    Dim regex As Object, found As Object, item As Object, value As String, kind As String, where As String, notes As String, pos As Long, replacement As String, field As String, node As Object, nodes As Object, packet As Object, packets As Object
4197     cleaned = data
4198     unsafe = False
4199     On Error GoTo PlanStopped
4200     pdfPhase = "string scan"
4201     Set regex = CreateObject("VBScript.RegExp")
4202     regex.Global = True
4203     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
4204     Set streamSpans = regex.Execute(data)
4205     regex.Pattern = "(/([A-Za-z0-9#]+)\s*)?(\(|<([0-9a-fA-F\s]*)>)"
4206     Set found = regex.Execute(data)
4207     skipTo = 0
4208     For Each item In found
4209         If item.FirstIndex < skipTo Then GoTo StringDone
4210         value = CStr(item.SubMatches(2))
4211         pos = item.FirstIndex + Len(item.Value) - Len(value) + 1
4212         If value = "(" Then
            ' A real scanner: nested parentheses and backslash escapes. Inside a raw stream it stops at the stream's end.
4214             literalLimit = Len(data)
4215             inRaw = False
4216             Do While streamAt < streamSpans.Count
4217                 If streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length >= pos Then Exit Do
4218                 streamAt = streamAt + 1
            Loop
4220             If streamAt < streamSpans.Count Then
4221                 If streamSpans.Item(streamAt).FirstIndex < pos Then inRaw = True: literalLimit = streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length
            End If
4223             literalEnd = PdfLiteralEnd(data, pos, literalLimit)
4224             If literalEnd = 0 Then
4225                 If inRaw Then
4226                     skipTo = literalLimit
4227                     GoTo StringDone
                End If
4229                 If Len(notes) > 0 Then notes = notes & "; "
4230                 kind = PdfKind(data)
4231                 If Len(kind) = 0 Then kind = "an unknown name kind"
4232                 notes = notes & "elsewhere held " & kind
4233                 PdfAddSpot kind, data, pos
4234                 unsafe = True
4235                 Exit For
            End If
4237             value = Mid$(data, pos, literalEnd - pos + 1)
4238             skipTo = literalEnd
        End If
4240         kind = PdfKind(PdfDecoded(value))
4241         If Len(kind) > 0 Then
4242             keyName = PdfNameDecoded(CStr(item.SubMatches(1)))
4243             where = "/" & keyName
4244             If InStr("|Author|Title|Creator|Producer|Subject|Keywords|", "|" & keyName & "|") = 0 Or Len(keyName) = 0 Then where = "elsewhere": unsafe = True
4245             If InStrRev(Left$(data, item.FirstIndex), "<<") <= InStrRev(Left$(data, item.FirstIndex), ">>") Then where = "elsewhere": unsafe = True
4246             If PdfInStream(data, pos) Then where = "inside a content stream": unsafe = True
4247             If Len(notes) > 0 Then notes = notes & "; "
4248             notes = notes & where & " held " & kind
4249             If where = "elsewhere" Then PdfAddSpot kind, data, pos
4250             If where <> "inside a content stream" And where <> "elsewhere" Then
4251                 replacement = "(" & String$(Len(value) - 2, "x") & ")"
4252                 If Left$(value, 1) = "<" Then replacement = "<" & String$(Len(value) - 2, "0") & ">"
4253                 Mid$(cleaned, pos, Len(value)) = replacement
            End If
        End If
StringDone:
    Next item
4258     pdfPhase = "xmp scan"
4259     regex.Pattern = "<(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)\b[\s\S]*?</(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)>"
4260     Set packets = regex.Execute(data)
4261     For Each packet In packets
4262         regex.Pattern = "<[^>]*>|[^<]+"
4263         Set nodes = regex.Execute(packet.Value)
4264         field = "elsewhere"
4265         Set fieldStack = New Collection
4266         For Each node In nodes
4267             value = node.Value
4268             decodedKind = PdfKind(PdfXmpDecoded(value, invalidReference))
4269             If invalidReference Then
4270                 If Len(notes) > 0 Then notes = notes & "; "
4271                 notes = notes & "elsewhere held an unknown name kind"
4272                 PdfAddSpot "an unknown name kind", data, packet.FirstIndex + node.FirstIndex + 1
4273                 unsafe = True
            End If
4275             If Left$(value, 1) = "<" Then
4276                 If Len(decodedKind) > 0 Then
4277                     If Len(notes) > 0 Then notes = notes & "; "
4278                     notes = notes & "elsewhere held " & decodedKind
4279                     PdfAddSpot decodedKind, data, packet.FirstIndex + node.FirstIndex + 1
4280                     unsafe = True
                End If
4282                 If Left$(value, 2) = "</" Then
4283                     field = "elsewhere"
4284                     If fieldStack.Count > 0 Then
4285                         field = CStr(fieldStack(fieldStack.Count))
4286                         fieldStack.Remove fieldStack.Count
                    End If
                ElseIf Left$(value, 2) <> "<?" And Left$(value, 2) <> "<!" And Right$(value, 2) <> "/>" Then
4289                     fieldStack.Add field
4290                     allowed = False
4291                     For Each item In Array("dc:creator", "xmp:CreatorTool", "pdf:Producer", "dc:title", "dc:description", "pdf:Keywords")
4292                         regex.Pattern = "^<" & CStr(item) & "(\s|>|/)"
4293                         If regex.Test(value) Then field = CStr(item): allowed = True
                    Next item
4295                     If Not allowed Then
4296                         regex.Pattern = "^<rdf:(Seq|Bag|Alt|li)\b"
4297                         If Not regex.Test(value) Then field = "elsewhere"
                    End If
                End If
            Else
4301                 kind = decodedKind
4302                 If Len(kind) > 0 Then
4303                     pos = packet.FirstIndex + node.FirstIndex + 1
4304                     where = field
4305                     If PdfInStream(data, pos) And Not PdfPlainMetadata(data, pos) Then where = "inside a content stream"
4306                     If Len(notes) > 0 Then notes = notes & "; "
4307                     notes = notes & where & " held " & kind
4308                     If where = "elsewhere" Then PdfAddSpot kind, data, pos
4309                     If where = "elsewhere" Or where = "inside a content stream" Then
4310                         unsafe = True
                    Else
4312                         Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")
                    End If
                End If
            End If
        Next node
    Next packet
4318     pdfPhase = "stream scan"
4319     outside = cleaned
4320     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
4321     For Each item In regex.Execute(cleaned)
4322         kind = PdfKind(item.Value)
4323         If Len(kind) > 0 Then
4324             If Len(notes) > 0 Then notes = notes & "; "
4325             notes = notes & "inside a content stream held " & kind
4326             If PdfPlainMetadata(data, item.FirstIndex + 8) Then
4327                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream /Type /Metadata no filter held " & kind & "; decode helper " & scanHelperStatus
            Else
4329                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held " & kind & "; decode helper " & scanHelperStatus
            End If
4331             unsafe = True
        End If
4333         Mid$(outside, item.FirstIndex + 1, Len(item.Value)) = String$(Len(item.Value), ChrW(0))
    Next item
4335     pdfPhase = "outside scan"
4336     kind = PdfKind(outside)
4337     If Len(kind) > 0 Then
4338         If Len(notes) > 0 Then notes = notes & "; "
4339         notes = notes & "elsewhere held " & kind
4340         PdfAddSpot kind, data, PdfKindRegion(outside)
4341         unsafe = True
    End If
4343     PdfPlan = notes
4344     Exit Function
PlanStopped:
    ' The check itself stopped (an error in the step named by pdfPhase): an unexplained hit, held, and the caller still runs the decode helper.
4347     pdfFailure = "the " & pdfPhase & " step stopped with error " & CStr(Err.Number) & " at line " & CStr(Erl) & " (" & CleanError(Err.Description) & ")"
4348     Err.Clear
4349     unsafe = True
4350     If Len(notes) > 0 Then notes = notes & "; "
4351     notes = notes & "elsewhere held an unknown name kind"
4352     pdfSpots = pdfSpots & "an unknown name kind|" & IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "the " & pdfPhase & " step stopped with error" & vbLf
4353     Resume PlanDone
PlanDone:
4355     PdfPlan = notes
End Function

Private Sub PdfWrite(ByVal path As String, ByVal data As String)
    Dim stream As Object
4360     Set stream = CreateObject("ADODB.Stream")
4361     stream.Type = 2
4362     stream.Charset = "iso-8859-1"
4363     stream.Open
4364     stream.WriteText data
4365     stream.SaveToFile path, 2
4366     stream.Close
End Sub

Private Function ZlibPow2(ByVal n As Long) As Long
4370     ZlibPow2 = CLng(2 ^ n)
End Function

Private Function ZlibBits(ByVal need As Long) As Long
    ' The next need bits of the deflate stream, least significant first (the same reading as zlib's puff.c).
    Dim value As Long
4376     value = zlibBitBuf
4377     Do While zlibBitCnt < need
4378         If zlibPos > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4379         value = value Or (CLng(zlibIn(zlibPos)) * ZlibPow2(zlibBitCnt))
4380         zlibPos = zlibPos + 1
4381         zlibBitCnt = zlibBitCnt + 8
    Loop
4383     zlibBitBuf = value \ ZlibPow2(need)
4384     zlibBitCnt = zlibBitCnt - need
4385     ZlibBits = value And (ZlibPow2(need) - 1)
End Function

Private Sub ZlibPut(ByVal b As Long)
4389     If zlibOutLen >= zlibLimit Then Err.Raise 5, , "inflate: size"
4390     If zlibOutLen > UBound(zlibOut) Then ReDim Preserve zlibOut(0 To zlibOutLen * 2 + 1023)
4391     zlibOut(zlibOutLen) = CByte(b)
4392     zlibOutLen = zlibOutLen + 1
End Sub

Private Function ZlibBuild(ByRef count() As Long, ByRef symbol() As Long, ByVal start As Long, ByVal n As Long) As Long
    ' A canonical Huffman code from the lengths zlibLens(start ...): count per length, symbols in order. Returns the unused code space (0 = complete).
    Dim offs(0 To 15) As Long, i As Long, slack As Long
4398     For i = 0 To 15
4399         count(i) = 0
    Next i
4401     For i = 0 To n - 1
4402         count(zlibLens(start + i)) = count(zlibLens(start + i)) + 1
    Next i
4404     slack = 1
4405     For i = 1 To 15
4406         slack = slack * 2 - count(i)
4407         If slack < 0 Then Err.Raise 5, , "inflate: over-subscribed code"
    Next i
4409     offs(1) = 0
4410     For i = 1 To 14
4411         offs(i + 1) = offs(i) + count(i)
    Next i
4413     For i = 0 To n - 1
4414         If zlibLens(start + i) <> 0 Then
4415             symbol(offs(zlibLens(start + i))) = i
4416             offs(zlibLens(start + i)) = offs(zlibLens(start + i)) + 1
        End If
    Next i
4419     ZlibBuild = slack
End Function

Private Function ZlibDecode(ByRef count() As Long, ByRef symbol() As Long) As Long
    Dim code As Long, first As Long, idx As Long, length As Long, cnt As Long
4424     For length = 1 To 15
4425         code = code Or ZlibBits(1)
4426         cnt = count(length)
4427         If code - cnt < first Then
4428             ZlibDecode = symbol(idx + (code - first))
4429             Exit Function
        End If
4431         idx = idx + cnt
4432         first = (first + cnt) * 2
4433         code = code * 2
    Next length
4435     Err.Raise 5, , "inflate: bad code"
End Function

Private Sub ZlibCodes()
    Dim sym As Long, length As Long, dist As Long, k As Long
    Dim lenBase As Variant, lenExtra As Variant, distBase As Variant, distExtra As Variant
4441     lenBase = Array(3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258)
4442     lenExtra = Array(0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0)
4443     distBase = Array(1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577)
4444     distExtra = Array(0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6, 7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13)
4445     Do
4446         sym = ZlibDecode(zlibLenCount, zlibLenSym)
4447         If sym < 256 Then
4448             ZlibPut sym
        ElseIf sym = 256 Then
4450             Exit Do
        Else
4452             sym = sym - 257
4453             If sym >= 29 Then Err.Raise 5, , "inflate: bad length symbol"
4454             length = CLng(lenBase(sym)) + ZlibBits(CLng(lenExtra(sym)))
4455             sym = ZlibDecode(zlibDistCount, zlibDistSym)
4456             If sym >= 30 Then Err.Raise 5, , "inflate: bad distance symbol"
4457             dist = CLng(distBase(sym)) + ZlibBits(CLng(distExtra(sym)))
4458             If dist > zlibOutLen Then Err.Raise 5, , "inflate: distance too far back"
4459             For k = 1 To length
4460                 ZlibPut zlibOut(zlibOutLen - dist)
            Next k
        End If
    Loop
End Sub

Private Sub ZlibStored()
    Dim length As Long, k As Long
4468     zlibBitBuf = 0
4469     zlibBitCnt = 0
4470     If zlibPos + 3 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4471     length = CLng(zlibIn(zlibPos)) + CLng(zlibIn(zlibPos + 1)) * 256&
4472     If (length Xor (CLng(zlibIn(zlibPos + 2)) + CLng(zlibIn(zlibPos + 3)) * 256&)) <> 65535 Then Err.Raise 5, , "inflate: stored block length"
4473     zlibPos = zlibPos + 4
4474     If zlibPos + length - 1 > zlibEnd Then Err.Raise 5, , "inflate: out of input"
4475     For k = 1 To length
4476         ZlibPut zlibIn(zlibPos)
4477         zlibPos = zlibPos + 1
    Next k
End Sub

Private Sub ZlibFixed()
    Dim sym As Long
4483     For sym = 0 To 143
4484         zlibLens(sym) = 8
    Next sym
4486     For sym = 144 To 255
4487         zlibLens(sym) = 9
    Next sym
4489     For sym = 256 To 279
4490         zlibLens(sym) = 7
    Next sym
4492     For sym = 280 To 287
4493         zlibLens(sym) = 8
    Next sym
4495     ZlibBuild zlibLenCount, zlibLenSym, 0, 288
4496     For sym = 0 To 29
4497         zlibLens(sym) = 5
    Next sym
4499     ZlibBuild zlibDistCount, zlibDistSym, 0, 30
4500     ZlibCodes
End Sub

Private Sub ZlibDynamic()
    Dim nlen As Long, ndist As Long, ncode As Long, idx As Long, sym As Long, rep As Long, prev As Long, slack As Long, order As Variant
4505     order = Array(16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15)
4506     nlen = ZlibBits(5) + 257
4507     ndist = ZlibBits(5) + 1
4508     ncode = ZlibBits(4) + 4
4509     If nlen > 286 Or ndist > 30 Then Err.Raise 5, , "inflate: too many codes"
4510     For idx = 0 To 18
4511         zlibLens(idx) = 0
    Next idx
4513     For idx = 0 To ncode - 1
4514         zlibLens(CLng(order(idx))) = ZlibBits(3)
    Next idx
4516     If ZlibBuild(zlibLenCount, zlibLenSym, 0, 19) <> 0 Then Err.Raise 5, , "inflate: incomplete code-length code"
4517     idx = 0
4518     Do While idx < nlen + ndist
4519         sym = ZlibDecode(zlibLenCount, zlibLenSym)
4520         If sym < 16 Then
4521             zlibLens(idx) = sym
4522             idx = idx + 1
        Else
4524             prev = 0
4525             If sym = 16 Then
4526                 If idx = 0 Then Err.Raise 5, , "inflate: repeat with no previous length"
4527                 prev = zlibLens(idx - 1)
4528                 rep = 3 + ZlibBits(2)
            ElseIf sym = 17 Then
4530                 rep = 3 + ZlibBits(3)
            Else
4532                 rep = 11 + ZlibBits(7)
            End If
4534             If idx + rep > nlen + ndist Then Err.Raise 5, , "inflate: too many lengths"
4535             Do While rep > 0
4536                 zlibLens(idx) = prev
4537                 idx = idx + 1
4538                 rep = rep - 1
            Loop
        End If
    Loop
4542     If zlibLens(256) = 0 Then Err.Raise 5, , "inflate: no end-of-block code"
4543     slack = ZlibBuild(zlibLenCount, zlibLenSym, 0, nlen)
4544     If slack <> 0 And nlen <> zlibLenCount(0) + zlibLenCount(1) Then Err.Raise 5, , "inflate: incomplete literal code"
4545     slack = ZlibBuild(zlibDistCount, zlibDistSym, nlen, ndist)
4546     If slack <> 0 And ndist <> zlibDistCount(0) + zlibDistCount(1) Then Err.Raise 5, , "inflate: incomplete distance code"
4547     ZlibCodes
End Sub

Private Sub ZlibInflate(ByVal first As Long, ByVal last As Long, ByVal limit As Long)
    ' Raw deflate from zlibIn(first .. last) into zlibOut(0 .. zlibOutLen - 1); raises on bad data or more than limit bytes out.
    Dim finalBlock As Long, kind As Long
4553     zlibPos = first
4554     zlibEnd = last
4555     zlibBitBuf = 0
4556     zlibBitCnt = 0
4557     zlibOutLen = 0
4558     zlibLimit = limit
4559     ReDim zlibOut(0 To 4095)
4560     Do
4561         finalBlock = ZlibBits(1)
4562         kind = ZlibBits(2)
4563         Select Case kind
            Case 0
4565                 ZlibStored
            Case 1
4567                 ZlibFixed
            Case 2
4569                 ZlibDynamic
            Case Else
4571                 Err.Raise 5, , "inflate: bad block type"
        End Select
    Loop While finalBlock = 0
End Sub

Private Function ZlibAdlerMatches(ByVal at As Long) As Boolean
    ' True when the Adler-32 of zlibOut equals the four big-endian bytes at zlibIn(at ...).
    Dim a As Long, b As Long, i As Long
4579     a = 1
4580     b = 0
4581     For i = 0 To zlibOutLen - 1
4582         a = (a + zlibOut(i)) Mod 65521
4583         b = (b + a) Mod 65521
    Next i
4585     ZlibAdlerMatches = (b = CLng(zlibIn(at)) * 256& + CLng(zlibIn(at + 1))) And (a = CLng(zlibIn(at + 2)) * 256& + CLng(zlibIn(at + 3)))
End Function

Private Function PdfTrimEnd(ByVal text As String) As String
    Dim n As Long, code As Long
4590     n = Len(text)
4591     Do While n > 0
4592         code = AscW(Mid$(text, n, 1))
4593         If code > 32 And code <> 133 And code <> 160 Then Exit Do
4594         n = n - 1
    Loop
4596     PdfTrimEnd = Left$(text, n)
End Function

Private Function PdfNamesDecoded(ByVal dict As String) As String
    ' The dictionary with every #xx escape inside a name replaced by its character (a name may hide a word behind #xx).
    Dim names As Object, hexes As Object, m As Object, h As Object, tokenText As String, result As String, at As Long
4602     Set names = CreateObject("VBScript.RegExp")
4603     names.Global = True
4604     names.Pattern = "/[^\x00\t\n\f\r ()<>\[\]{}/%]*"
4605     Set hexes = CreateObject("VBScript.RegExp")
4606     hexes.Global = True
4607     hexes.Pattern = "#([0-9A-Fa-f]{2})"
4608     at = 1
4609     For Each m In names.Execute(dict)
4610         result = result & Mid$(dict, at, m.FirstIndex + 1 - at)
4611         tokenText = CStr(m.Value)
4612         For Each h In hexes.Execute(m.Value)
4613             tokenText = Replace(tokenText, CStr(h.Value), ChrW(CLng("&H" & CStr(h.SubMatches(0)))))
        Next h
4615         result = result & tokenText
4616         at = m.FirstIndex + m.Length + 1
    Next m
4618     PdfNamesDecoded = result & Mid$(dict, at)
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
4630     On Error GoTo Held
4631     started = Timer
4632     source = FreeFile
4633     Open path For Binary Access Read As #source
4634     ReDim bytes(0 To LOF(source) - 1)
4635     Get #source, 1, bytes
4636     Close #source
4637     source = 0
4638     text = ReadLatin1(path, 2147483647)
4639     Set sink = CreateObject("ADODB.Stream")
4640     sink.Type = 1
4641     sink.Open
4642     Set metaSink = CreateObject("ADODB.Stream")
4643     metaSink.Type = 1
4644     metaSink.Open
4645     newline(0) = 10
4646     zlibIn = bytes
4647     Set streams = CreateObject("VBScript.RegExp")
4648     streams.Global = True
4649     streams.Pattern = "\bstream(?:\r\n|\r|\n)"
4650     Set rxLength = CreateObject("VBScript.RegExp")
4651     rxLength.Pattern = "/Length\s+(\d+)\b(?!\s+\d+\s+R)"
4652     Set rxFilter = CreateObject("VBScript.RegExp")
4653     rxFilter.Pattern = "/Filter\b"
4654     Set rxFlate = CreateObject("VBScript.RegExp")
4655     rxFlate.Pattern = "/Filter\s*/FlateDecode\b"
4656     Set rxPredictor = CreateObject("VBScript.RegExp")
4657     rxPredictor.Pattern = "/Predictor\s+(\d+)"
4658     Set rxMeta = CreateObject("VBScript.RegExp")
4659     rxMeta.Pattern = "/Type\s*/Metadata\b"
4660     Set rxName = CreateObject("VBScript.RegExp")
4661     rxName.Pattern = "/[^\x00\t\n\f\r ()<>\[\]{}/%]*#"
4662     For Each m In streams.Execute(text)
4663         elapsed = Timer - started
4664         If elapsed < 0 Then elapsed = elapsed + 86400#
4665         If elapsed > 60 Then
4666             scanHelperStatus = "timeout"
4667             GoTo Held
        End If
4669         prefix = PdfTrimEnd(Left$(text, m.FirstIndex))
4670         If Right$(prefix, 2) <> ">>" Then GoTo Held
4671         depth = 1
4672         i = Len(prefix) - 2
4673         Do While i > 0 And depth > 0
4674             i = i - 1
4675             pair = Mid$(prefix, IIf(i - 1 > 0, i - 1, 0) + 1, 2)
4676             If pair = ">>" Then
4677                 depth = depth + 1
4678                 i = i - 1
            ElseIf pair = "<<" Then
4680                 depth = depth - 1
4681                 i = i - 1
            End If
        Loop
4684         If depth <> 0 Then GoTo Held
4685         dict = PdfNamesDecoded(Mid$(prefix, i + 1))
4686         If rxName.Test(dict) Then GoTo Held
4687         Set found = rxLength.Execute(dict)
4688         If found.Count = 0 Then GoTo Held
4689         start = m.FirstIndex + m.Length
4690         size = CLng(found(0).SubMatches(0))
4691         endAt = InStr(start + 1, text, "endstream") - 1
4692         If endAt < start + size Then GoTo Held
4693         tail = Mid$(text, start + size + 1, endAt - start - size)
4694         If tail <> "" And tail <> vbCr And tail <> vbLf And tail <> vbCrLf Then GoTo Held
4695         If rxFilter.Test(dict) Then
4696             If Not rxFlate.Test(dict) Then GoTo Held
4697             Set found = rxPredictor.Execute(dict)
4698             If found.Count > 0 Then
4699                 If CLng(found(0).SubMatches(0)) >= 2 Then GoTo Held
            End If
4701             If size < 8 Then GoTo Held
4702             cmf = bytes(start)
4703             flg = bytes(start + 1)
4704             If (cmf And 15) <> 8 Or (cmf \ 16) > 7 Or ((cmf * 256& + flg) Mod 31) <> 0 Or (flg And 32) <> 0 Then GoTo Held
4705             ZlibInflate start + 2, start + size - 5, 4194304
4706             If Not ZlibAdlerMatches(start + size - 4) Then GoTo Held
4707             total = total + zlibOutLen + 1
4708             If total > 4194304 Then GoTo Held
4709             Set target = sink
4710             If rxMeta.Test(dict) Then Set target = metaSink
4711             If zlibOutLen > 0 Then
4712                 ReDim Preserve zlibOut(0 To zlibOutLen - 1)
4713                 target.Write zlibOut
            End If
4715             target.Write newline
        End If
    Next m
4718     sink.SaveToFile outputBase, 2
4719     metaSink.SaveToFile outputBase & ".metadata", 2
4720     sink.Close
4721     metaSink.Close
4722     channel = FreeFile
4723     Open outputBase & ".status" For Output As #channel
4724     Print #channel, "ok"
4725     Close #channel
4726     PdfDecode = True
4727     Exit Function
Held:
4729     On Error Resume Next
4730     If source <> 0 Then Close #source
4731     sink.Close
4732     metaSink.Close
4733     channel = FreeFile
4734     Open outputBase & ".status" For Output As #channel
4735     Print #channel, "held:unreadable"
4736     Close #channel
4737     Err.Clear
4738     PdfDecode = False
End Function

Private Function PdfStreams(ByVal path As String, ByVal data As String) As String
    Dim fs As Object, tempDir As String, scanFile As String
    Dim decoded As String, cleaned As String, notes As String, kind As String, unsafe As Boolean, where As String, label As Variant, scanPass As Long, scanPath As String
    Dim failureNumber As Long, failureText As String
4745     On Error GoTo Failed
4746     scanTried = True
4747     pdfPhase = "decode helper"
4748     Set fs = CreateObject("Scripting.FileSystemObject")
4749     tempDir = fs.BuildPath(fs.GetSpecialFolder(2), "FixtureScan-" & fs.GetTempName)
4750     If Len(currentFolder) > 0 Then
4751         If LCase$(Left$(fs.GetAbsolutePathName(tempDir), Len(fs.GetAbsolutePathName(currentFolder)) + 1)) = LCase$(fs.GetAbsolutePathName(currentFolder) & "\") Then Err.Raise 5, , "scan temp must be outside the output folder"
    End If
4753     fs.CreateFolder tempDir
4754     scanTempDir = tempDir
4755     scanFile = fs.BuildPath(tempDir, "FixtureScan-decoded.bin")
    ' The decode is done by PdfDecode, in this macro (no helper program is started). A timeout (60 s) or any stream it cannot read holds the file.
4757     If Not PdfDecode(path, scanFile) Then
4758         If scanHelperStatus = "timeout" Then AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper timeout"
4759         GoTo Held
    End If
4761     If Not fs.FileExists(scanFile & ".status") Then GoTo Held
4762     If Trim$(ReadLatin1(scanFile & ".status", 256)) <> "ok" Then GoTo Held
4763     scanHelperStatus = "ok"
4764     For scanPass = 0 To 1
4765         scanPath = scanFile
4766         where = "inside a content stream"
4767         If scanPass = 1 Then
4768             scanPath = scanFile & ".metadata"
4769             where = "in compressed metadata"
        End If
4771         decoded = ReadLatin1(scanPath, 4194304)
4772         pdfSpotScope = "in the decoded " & IIf(scanPass = 1, "metadata", "content streams")
4773         notes = PdfPlan(decoded, cleaned, unsafe)
4774         pdfSpotScope = ""
4775         pdfPhase = "decode helper"
4776         kind = PdfKind(decoded)
4777         If Len(notes) > 0 Or Len(kind) > 0 Then
4778             If Len(kind) = 0 Then
4779                 For Each label In Array("user name", "profile folder", "computer name", "domain", "logon server")
4780                     If InStr(notes, CStr(label)) > 0 Then kind = kind & IIf(Len(kind) > 0, " / ", "") & CStr(label)
                Next label
4782                 If Len(kind) = 0 Then kind = PdfKind(data)
4783                 If Len(kind) = 0 Then kind = "an unknown name kind"
            End If
4785             If Len(PdfStreams) > 0 Then PdfStreams = PdfStreams & "; "
4786             If Len(notes) > 0 Then
4787                 For Each label In Split(notes, "; ")
4788                     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(label) & "; stream /FlateDecode; decode helper ok"
                Next label
4790                 PdfStreams = PdfStreams & notes
            Else
4792                 PdfStreams = PdfStreams & where & " held " & kind
4793                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & where & " held " & kind & "; stream /FlateDecode; decode helper ok"
            End If
        End If
    Next scanPass
ScanCleanup:
4798     On Error Resume Next
4799     Set fs = CreateObject("Scripting.FileSystemObject")
4800     If Len(tempDir) > 0 Then
4801         ScanTempRemove tempDir
    End If
4803     If Err.Number <> 0 Then
4804         PdfStreams = "a compressed part it could not read held an unknown name kind"
4805         Err.Clear
    Else
4807         scanTempDir = ""
    End If
4809     On Error GoTo 0
4810     If failureNumber <> 0 Then Err.Raise failureNumber, "PdfStreams", failureText
4811     Exit Function
Held:
4813     If scanHelperStatus <> "timeout" Then scanHelperStatus = "held:unreadable"
4814     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper " & scanHelperStatus
4815     PdfStreams = "a compressed part it could not read held an unknown name kind"
4816     GoTo ScanCleanup
Failed:
4818     failureNumber = Err.Number: failureText = Err.Description
4819     Resume ScanCleanup
End Function

Private Function PdfGuard(ByVal path As String) As String
    Dim data As String, cleaned As String, again As String, notes As String, remaining As String, unsafe As Boolean, hit As Variant
    Dim failureNumber As Long, failureLine As Long, failureText As String
4825     stepLabel = currentIdentity & ": pdf privacy check"
4826     scanHelperStatus = "not run"
4827     scanTried = False
4828     pdfPhase = "read"
4829     pdfSpots = ""
4830     pdfSpotScope = ""
4831     pdfFailure = ""
4832     On Error GoTo Failed
4833     data = ReadLatin1(path, 4194304)
4834     pdfPhase = "check"
4835     notes = PdfPlan(data, cleaned, unsafe)
4836     remaining = PdfStreams(path, data)
4837     PdfLogSpots
4838     If Len(pdfFailure) > 0 Then AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf check stopped: " & pdfFailure & "; decode helper " & scanHelperStatus
4839     If Len(remaining) > 0 Then
4840         If Len(notes) > 0 Then
4841             For Each hit In Split(notes, "; ")
4842                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
            Next hit
4844             remaining = notes & "; " & remaining
        End If
4846         PdfGuard = remaining
4847         Exit Function
    End If
4849     If Len(notes) = 0 Then Exit Function
4850     For Each hit In Split(notes, "; ")
4851         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
    Next hit
4853     If unsafe Then
4854         PdfGuard = notes
4855         Exit Function
    End If
4857     pdfPhase = "write"
4858     PdfWrite path, cleaned
4859     data = ReadLatin1(path, 4194304)
4860     If data <> cleaned Then PdfGuard = notes & "; write/read verification failed": Exit Function
4861     remaining = PdfStreams(path, data)
4862     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = remaining: Exit Function
4863     pdfPhase = "re-check"
4864     remaining = PdfPlan(data, again, unsafe)
4865     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = notes & "; re-check found a hit": Exit Function
4866     For Each hit In Split(notes, "; ")
4867         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; replaced in place, re-checked clean"
    Next hit
4869     RecordMitigation "pdf-metadata-scrubbed", False, True
4870     Exit Function
Failed:
    ' The check stopped on an error. It says where (the step, the error number and the line), never a name; an unexplained hit stays held, and the decode helper
    ' still runs if it has not (an error before it must not leave a compressed part unread).
4874     failureLine = Erl
4875     failureNumber = Err.Number
4876     failureText = CleanError(Err.Description)
4877     Err.Clear
4878     If Len(notes) = 0 Then notes = "elsewhere held an unknown name kind"
4879     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at the check itself, which stopped in the " & pdfPhase & " step with error " & CStr(failureNumber) & " at line " & CStr(failureLine) & " (" & failureText & "); decode helper " & scanHelperStatus
4880     If Not scanTried And Len(data) > 0 Then
4881         On Error Resume Next
4882         remaining = PdfStreams(path, data)
4883         Err.Clear
4884         On Error GoTo 0
4885         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf decode helper run after the stop: " & scanHelperStatus
4886         If Len(remaining) > 0 Then notes = notes & "; " & remaining
    End If
4888     PdfLogSpots
4889     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & notes & "; decode helper " & scanHelperStatus
4890     PdfGuard = notes & "; could not be checked or scrubbed"
End Function

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
4896     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
    BudgetCheck
4899     value = CStr(doc.SummaryInfo(field))
4900     If Err.Number <> 0 Then
4901         Err.Clear
4902         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
4904         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
4906         result = NEUTRAL_VALUE
    Else
4908         result = "set by SolidWorks (redacted)"
    End If
4910     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
4915     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
4921     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
4926     For field = 2 To 5
4927         status = SummaryStatus(field)
4928         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
4934     labels = Array("author", "keywords", "comment", "savedby")
4935     For field = 2 To 5
4936         status = rbStatus(field)
4937         If Len(status) = 0 Then status = "not read"
4938         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
4940     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
4946     If launched Then
4947         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
4949         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
4951         note = "user name notice: shown, answer OK"
    End If
4953     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
4958     Set stream = CreateObject("ADODB.Stream")
4959     stream.Type = 2
4960     stream.Charset = charset
4961     stream.Open
4962     stream.LoadFromFile path
4963     text = stream.ReadText
4964     stream.Close
4965     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
4971     Set stream = CreateObject("ADODB.Stream")
4972     stream.Type = 2
4973     stream.Charset = "utf-8"
4974     stream.Open
4975     stream.WriteText text
4976     stream.Position = 0
4977     stream.Type = 1
4978     stream.Position = 3
4979     again = stream.Read
4980     stream.Close
4981     same = (UBound(again) = UBound(bytes))
4982     If same Then
4983         For i = 0 To UBound(bytes)
4984             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
4987     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
4995     Set stream = CreateObject("ADODB.Stream")
4996     stream.Type = 1
4997     stream.Open
4998     stream.LoadFromFile path
4999     size = stream.Size
5000     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
5001     If size = 0 Then
5002         stream.Close
5003         sweepEncoding = "utf-8"
5004         SweepRead = ""
5005         Exit Function
    End If
5007     bytes = stream.Read
5008     stream.Close
5009     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
5010         sweepEncoding = "utf-16-le-bom"
5011         SweepRead = SweepText(path, "unicode")
5012         Exit Function
    End If
5014     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
5015         sweepEncoding = "utf-16-be-bom"
5016         SweepRead = SweepText(path, "unicodeFFFE")
5017         Exit Function
    End If
5019     If size >= 3 Then
5020         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
5021             sweepEncoding = "utf-8-bom"
5022             SweepRead = SweepText(path, "utf-8")
5023             Exit Function
        End If
    End If
5026     For i = 0 To UBound(bytes)
5027         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
5029     text = SweepText(path, "utf-8")
5030     If SweepReencodes(text, bytes) Then
5031         sweepEncoding = "utf-8"
5032         SweepRead = text
5033         Exit Function
    End If
5035     sweepEncoding = "ansi"
5036     channel = FreeFile
5037     Open path For Binary Access Read As #channel
5038     text = Space$(LOF(channel))
5039     Get #channel, , text
5040     Close #channel
5041     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
5047     Select Case sweepEncoding
        Case "utf-8"
5049             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
5051             Set stream = CreateObject("ADODB.Stream")
5052             stream.Type = 2
5053             If sweepEncoding = "utf-16-le-bom" Then
5054                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
5056                 stream.Charset = "unicodeFFFE"
            Else
5058                 stream.Charset = "utf-8"
            End If
5060             stream.Open
5061             stream.WriteText text
5062             stream.SaveToFile path, 2
5063             stream.Close
        Case Else
5065             Set fs = CreateObject("Scripting.FileSystemObject")
5066             If fs.FileExists(path) Then fs.DeleteFile path, True
5067             channel = FreeFile
5068             Open path For Binary Access Write As #channel
5069             Put #channel, , text
5070             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
5077     Set stream = CreateObject("ADODB.Stream")
5078     stream.Type = 2
5079     stream.Charset = "iso-8859-1"
5080     stream.Open
5081     stream.LoadFromFile path
5082     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
5083     text = stream.ReadText
5084     stream.Close
5085     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
5091     Set stream = CreateObject("ADODB.Stream")
5092     stream.Type = 2
5093     stream.Charset = charset
5094     stream.Open
5095     stream.WriteText text
5096     stream.Position = 0
5097     stream.Type = 1
5098     If charset = "utf-8" Then skip = 3
5099     If charset = "unicode" Then skip = 2
5100     stream.Position = skip
5101     If stream.Size > skip Then
5102         bytes = stream.Read
5103         For i = 0 To UBound(bytes)
5104             result = result & ChrW(bytes(i))
        Next i
    End If
5107     stream.Close
5108     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
5114     ok = True
5115     For i = 1 To Len(text)
5116         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
5118     If ok Then
5119         For i = 1 To Len(text)
5120             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
5123     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
5129     For code = 65 To 90
5130         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
5132     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
5140     unit = 1
5141     If wide Then unit = 2
5142     If Len(needle) > 0 Then
5143         pos = InStr(1, data, needle, vbBinaryCompare)
5144         Do While pos > 0 And Not found
5145             before = ""
5146             after = ""
5147             If pos > unit Then before = Mid$(data, pos - unit, 1)
5148             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
5149             If word Then
5150                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
5152                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
5154             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
5157     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
5165     data = AsciiLower(ReadLatin1(path, 4194304))
5166     words(0) = EnvText("USERNAME")
5167     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
5168     words(2) = EnvText("COMPUTERNAME")
5169     words(3) = EnvText("USERDOMAIN")
5170     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
5171     For k = 0 To 4
5172         word = words(k)
5173         If Len(word) > 0 Then
5174             isWord = NameInsideComponents(LCase$(word))
5175             forms(0) = word
5176             forms(1) = LCase$(word)
5177             forms(2) = UCase$(word)
5178             For f = 0 To 2
5179                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
5180                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
5181                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
5182                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
5184                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
5189     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
5194     For attempt = 1 To 3
5195         If Not done Then
5196             On Error Resume Next
5197             Err.Clear
5198             If fs.FileExists(path) Then fs.DeleteFile path, True
5199             done = (Err.Number = 0 And Not fs.FileExists(path))
5200             Err.Clear
5201             On Error GoTo 0
        End If
    Next attempt
5204     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
5209     For attempt = 1 To 3
5210         If Not done Then
5211             On Error Resume Next
5212             Err.Clear
5213             fs.CreateTextFile(path, True).Close
5214             done = (Err.Number = 0)
5215             Err.Clear
5216             On Error GoTo 0
        End If
    Next attempt
5219     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
5223     If Len(notes) > 0 Then notes = notes & " | "
5224     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
5233     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
5234     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
5235     why = "stray file, name found"
5236     On Error Resume Next
5237     hit = StrayHasNeedle(path)
5238     If Err.Number <> 0 Then
5239         hit = True
5240         why = "stray file, unreadable"
5241         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
5243     Err.Clear
5244     On Error GoTo 0
5245     If Not hit Then Exit Sub
5246     If SweepDelete(fs, path) Then
5247         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
5249         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
5251         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
5252         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
5260     fileName = fs.GetFileName(path)
5261     ext = LCase$(fs.GetExtensionName(path))
5262     If LCase$(Left$(fileName, 12)) = "fixturescan-" Then
5263         privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
5264         SweepNote notes, "zip refused: scan temp in output folder"
5265         Exit Sub
    End If
5267     If InStr(", " & privateStuck & ", ", ", " & fileName & ", ") > 0 Then Exit Sub
5268     If ext = "pdf" Then
5269         If Not nameHolds Is Nothing Then
5270             If nameHolds.Exists(fileName) Then
5271                 If Not namesAllowed Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
5272                 Exit Sub
            End If
        End If
    End If
5276     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
5277         If Not SweepDelete(fs, path) Then
5278             If SweepTruncate(fs, path) Then
5279                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
5281                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
5284         Exit Sub
    End If
5286     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
5287         SweepStray fs, path, fileName, ext, notes
5288         Exit Sub
    End If
5290     For attempt = 1 To 3
5291         If Not done Then
5292             On Error Resume Next
5293             Err.Clear
5294             text = SweepRead(path)
5295             If Err.Number = 0 Then
5296                 cleaned = PrivacyScrub(text)
5297                 If cleaned <> text Then SweepWrite path, cleaned
            End If
5299             done = (Err.Number = 0)
5300             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
5301             Err.Clear
5302             On Error GoTo 0
        End If
    Next attempt
5305     If done Then Exit Sub
5306     reason = "unreadable"
5307     If capped Then reason = "too large to check (over 4 MB)"
5308     sweepEmptiedCount = sweepEmptiedCount + 1
5309     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
5310     sweepEmptied = sweepEmptied & fileName
5311     If SweepTruncate(fs, path) Then
5312         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
5314         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
5316         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
5317         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
5323     sweepListFailed = True
5324     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
5325     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
5330     On Error Resume Next
5331     Err.Clear
5332     Set here = fs.GetFolder(dirPath)
5333     If Err.Number = 0 Then Set children = here.Files
5334     If Err.Number = 0 Then
5335         For Each item In children
5336             list = list & item.Path & vbLf
        Next item
    End If
5339     If Err.Number <> 0 Then SweepListFailure dirPath, notes
5340     entries = Split(list, vbLf)
5341     For i = 0 To UBound(entries)
5342         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
5344     list = ""
5345     If Not here Is Nothing Then Set children = here.SubFolders
5346     If Err.Number = 0 And Not here Is Nothing Then
5347         For Each item In children
5348             list = list & item.Path & vbLf
        Next item
    End If
5351     If Err.Number <> 0 Then SweepListFailure dirPath, notes
5352     entries = Split(list, vbLf)
5353     For i = 0 To UBound(entries)
5354         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
5361     Set fs = CreateObject("Scripting.FileSystemObject")
5362     SweepFolder fs, folder, notes
5363     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
5364     If sweepAnsiSkipped Then
5365         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
5366         sweepAnsiSkipped = False
    End If
5368     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5377     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5380     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5383     doc.SummaryInfo(4) = ""
5384     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
    BudgetCheck
5387     doc.SummaryInfo(5) = NEUTRAL_VALUE
5388     Err.Clear
5389     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
    BudgetCheck
5392     Set manager = doc.Extension.CustomPropertyManager("")
5393     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
    BudgetCheck
5396         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
    BudgetCheck
5399         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
    BudgetCheck
5403     configs = doc.GetConfigurationNames()
5404     If Not IsEmpty(configs) Then
5405         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
    BudgetCheck
5408             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
5409             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
    BudgetCheck
5412                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
    BudgetCheck
5415                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
5423     text = Replace(text, "\", "\\")
5424     text = Replace(text, Chr$(34), "\" & Chr$(34))
5425     text = Replace(text, vbCr, "\r")
5426     text = Replace(text, vbLf, "\n")
5427     text = Replace(text, vbTab, "\t")
5428     For code = 0 To 31
5429         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
5431     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
5436     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
5437     Set regex = CreateObject("VBScript.RegExp")
5438     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
5442     text = PrivacyScrub(text)
5443     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
5444     text = regex.Replace(text, "<path>")
5445     regex.Pattern = "\\\\[^\s""']+"
5446     text = regex.Replace(text, "<path>")
5447     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
5448     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
5453     Set stream = CreateObject("ADODB.Stream")
5454     stream.Type = 2
5455     stream.Charset = "utf-8"
5456     stream.Open
5457     stream.WriteText text
5458     stream.Position = 0
5459     stream.Type = 1
5460     stream.Position = 3
5461     Set binaryStream = CreateObject("ADODB.Stream")
5462     binaryStream.Type = 1
5463     binaryStream.Open
5464     stream.CopyTo binaryStream
5465     binaryStream.SaveToFile path, 2
5466     binaryStream.Close
5467     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
5473     If Not replayingPicks Then RememberPick entity, appendSelection, mark
5474     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
    BudgetCheck
5477     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
    BudgetCheck
5480     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
    BudgetCheck
5484     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
    BudgetCheck
5487     If TypeOf entity Is SldWorks.SketchSegment Then
5488         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
    BudgetCheck
5491         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
5493         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
    BudgetCheck
5498         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
5499         selected = TryTopologySelect(topology, appendSelection, data)
5500         afterSelect = before
5501         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
    BudgetCheck
5504             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
5505             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
5506             If Select4Grew(appendSelection, before, afterSelect) Then
5507                 RecordMitigation "select4-false-but-selected", True
5508                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
5509                 selected = True
            End If
        End If
5512         If Not selected Then
5513             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
    BudgetCheck
5516             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
5517                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
5519             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
5526     If Not appendSelection Then pickCount = 0
5527     If pickCount < 0 Then Exit Sub
5528     If pickCount > 3 Then
5529         pickCount = -1
5530         Exit Sub
    End If
5532     Set pickEntities(pickCount) = entity
5533     pickAppends(pickCount) = appendSelection
5534     pickMarks(pickCount) = mark
5535     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
5541     If appendSelection Then
5542         Select4Grew = (after = before + 1)
    Else
5544         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
5553     If Not appendSelection Then Exit Function
5554     RecordMitigation "multiselect2-append-count", True
5555     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
5556     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
5557     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
5558     If after <> before + 1 Then Exit Function
5559     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
5560     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
5566     If Not IsArray(matrix) Then Exit Function
5567     first = LBound(matrix)
5568     If UBound(matrix) - first < 12 Then Exit Function
5569     For i = 0 To 12
5570         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
5572     For i = 0 To 2
5573         For j = 0 To 2
5574             dot = 0#
5575             For k = 0 To 2
5576                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
5578             expected = 0#
5579             If i = j Then expected = 1#
5580             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
5583     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
5589     first = LBound(matrix)
5590     scaleFactor = CDbl(matrix(first + 12))
5591     For j = 0 To 2
5592         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
5594     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
5599     For i = LBound(values) To UBound(values)
5600         If i > LBound(values) Then text = text & ","
5601         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
5603     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
5607     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
    BudgetCheck
5618     matrix = view.ModelToViewTransform.ArrayData
5619     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
5620     first = LBound(matrix)
5621     For i = 0 To 5
5622         ones = 0
5623         zeros = 0
5624         For j = 0 To 2
5625             If i < 3 Then
5626                 value = CDbl(matrix(first + 3 * i + j))
            Else
5628                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
5630             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
5631             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
5633         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
5635     For i = 0 To 2
5636         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
5643     first = LBound(matrix)
5644     For j = 0 To 2
5645         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
5647     For i = 0 To 2
5648         For j = 0 To 2
5649             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
5652     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
5658     first = LBound(matrix)
5659     For i = 0 To 2
5660         For j = 0 To 2
5661             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
5664     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
5668     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
5676     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
5681     For i = 0 To 2
5682         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
5684     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
5690     stored = record(key)
5691     If convert = 0 Then
5692         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
5694         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
5701     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
    BudgetCheck
5704         Set curve = entity.GetCurve()
5705         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
    BudgetCheck
5708             If curve.IsLine() Then
5709                 Set record = CreateObject("Scripting.Dictionary")
5710                 record("kind") = "line"
5711                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
    BudgetCheck
5714                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
    BudgetCheck
5717                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
    BudgetCheck
5720                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
    BudgetCheck
5724                 parameters = curve.CircleParams
5725                 Set record = CreateObject("Scripting.Dictionary")
5726                 record("kind") = "circle"
5727                 Set record("entity") = entity
5728                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
5730                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
5731                 record("radius") = CDbl(parameters(6))
5732                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
    BudgetCheck
5735                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function TransformPoint(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' A point through IMathTransform.ArrayData (row-vector convention): (p x R) * scale + translation.
5743     TransformPoint = MatrixPoint(matrix, CDbl(point(0)), CDbl(point(1)), CDbl(point(2)))
End Function

Private Function TransformDirection(ByVal matrix As Variant, ByVal v As Variant) As Variant
    ' A direction (a circle's axis) through the rotation only.
    Dim first As Long, j As Long, result(2) As Double
5749     first = LBound(matrix)
5750     For j = 0 To 2
5751         result(j) = CDbl(v(0)) * CDbl(matrix(first + j)) + CDbl(v(1)) * CDbl(matrix(first + 3 + j)) + CDbl(v(2)) * CDbl(matrix(first + 6 + j))
    Next j
5753     TransformDirection = Array(result(0), result(1), result(2))
End Function

Private Function TransformIsIdentity(ByVal matrix As Variant) As Boolean
    Dim first As Long, i As Long, expected As Double
5758     first = LBound(matrix)
5759     For i = 0 To 12
5760         expected = 0#
5761         If i = 0 Or i = 4 Or i = 8 Or i = 12 Then expected = 1#
5762         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then Exit Function
    Next i
5764     TransformIsIdentity = True
End Function

Private Function TransformText(ByVal matrix As Variant) As String
    ' The translation in mm (and a note when the transform also turns or scales): the frame an edge list was read in, as logged.
    Dim first As Long, i As Long, expected As Double, turned As Boolean
5770     first = LBound(matrix)
5771     For i = 0 To 8
5772         expected = 0#
5773         If i = 0 Or i = 4 Or i = 8 Then expected = 1#
5774         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then turned = True
    Next i
5776     If Abs(CDbl(matrix(first + 12)) - 1#) > 0.000000001 Then turned = True
5777     TransformText = "(" & NumberList(Array(Round(CDbl(matrix(first + 9)) * 1000#, 6), Round(CDbl(matrix(first + 10)) * 1000#, 6), Round(CDbl(matrix(first + 11)) * 1000#, 6))) & ") mm" & IIf(turned, ", rotated or scaled", "")
End Function

Private Function ComponentTransform(ByVal component As Object) As Variant
    ' The component's real transform (IComponent2.Transform2, else GetTotalTransform(True)) as ArrayData, or Empty when neither reads or it is not a rotation.
    Dim data As Variant
5783     On Error Resume Next
    stepLabel = currentIdentity & ": ComponentTransform ArrayData"
    BudgetCheck
5786     data = component.Transform2.ArrayData
5787     If Err.Number <> 0 Or Not IsArray(data) Then
5788         Err.Clear
5789         data = Empty
    stepLabel = currentIdentity & ": ComponentTransform GetTotalTransform"
    BudgetCheck
5792         data = component.GetTotalTransform(True).ArrayData
    End If
5794     If Err.Number <> 0 Then
5795         Err.Clear
5796         data = Empty
    End If
5798     On Error GoTo 0
5799     If Not IsArray(data) Then Exit Function
5800     If Not MatrixUsable(data) Then Exit Function
5801     ComponentTransform = data
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal matrix As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once taken through `matrix`?
    Dim record As Object
5807     For Each record In mine
5808         If Not InsideBox(TransformPoint(matrix, record("p0")), box(1), box(2)) Then Exit Function
5809         If record("kind") = "line" Then
5810             If Not InsideBox(TransformPoint(matrix, record("p1")), box(1), box(2)) Then Exit Function
        End If
    Next record
5813     ComponentFits = True
End Function

Private Sub AddSilhouetteRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The straight silhouette edges (the side outline of a cylinder seen across its axis is one, not a model edge) of the entities
    ' IView.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge) answers, as line records marked silhouette. These are ISilhouetteEdge, not IEdge:
    ' GetCurve, GetStartPoint and GetEndPoint (an IMathPoint, read through ArrayData), and no vertices. An entity that cannot be read is counted and logged once.
    Dim entity As Variant, curve As Object, record As Object, isLine As Boolean, p0 As Variant, p1 As Variant, unreadable As Long, lastError As Long
5821     For Each entity In raw
5822         isLine = False
5823         On Error Resume Next
    stepLabel = currentIdentity & ": AddSilhouetteRecords GetCurve"
    BudgetCheck
5826         Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": AddSilhouetteRecords IsLine"
    BudgetCheck
5829         If Not curve Is Nothing Then isLine = curve.IsLine()
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
    BudgetCheck
5832         p0 = entity.GetStartPoint().ArrayData
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
    BudgetCheck
5835         p1 = entity.GetEndPoint().ArrayData
5836         If Err.Number <> 0 Then
5837             unreadable = unreadable + 1
5838             lastError = Err.Number
5839             isLine = False
        End If
5841         Err.Clear
5842         On Error GoTo 0
5843         If isLine Then
5844             Set record = CreateObject("Scripting.Dictionary")
5845             record("kind") = "line"
5846             Set record("entity") = entity
5847             record("p0") = Array(CDbl(p0(LBound(p0))), CDbl(p0(LBound(p0) + 1)), CDbl(p0(LBound(p0) + 2)))
5848             record("p1") = Array(CDbl(p1(LBound(p1))), CDbl(p1(LBound(p1) + 1)), CDbl(p1(LBound(p1) + 2)))
5849             record("silhouette") = True
    stepLabel = currentIdentity & ": AddSilhouetteRecords Add"
    BudgetCheck
5852             found.Add record
        End If
    Next entity
5855     If unreadable > 0 Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & CStr(unreadable) & " silhouette edge" & IIf(unreadable = 1, "", "s") & " could not be read (ISilhouetteEdge GetCurve, GetStartPoint or GetEndPoint raised error " & CStr(lastError) & ")"
End Sub

Private Function AssemblyOwnPrefix(ByVal prefix As String, ByVal own As String) As Boolean
    Dim tail As String, i As Long
5860     If Len(own) = 0 Then Exit Function
5861     If StrComp(prefix, own, vbTextCompare) = 0 Then AssemblyOwnPrefix = True: Exit Function
5862     If StrComp(Left$(prefix, Len(own) + 1), own & "-", vbTextCompare) <> 0 Then Exit Function
5863     tail = Mid$(prefix, Len(own) + 2)
5864     If Len(tail) = 0 Then Exit Function
5865     For i = 1 To Len(tail)
5866         If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Exit Function
    Next i
5868     AssemblyOwnPrefix = True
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
5882     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
    BudgetCheck
5885     shown = view.GetVisibleComponents()
5886     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
5888     For Each component In shown
5889         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
5892         shownNames = shownNames & CStr(component.Name2)
5893         shownCount = shownCount + 1
    Next component
5895     If Not silhouettes Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
5896     seen = ","
5897     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
5900         label = CStr(component.Name2)
5901         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
        ' Only a prefix that is exactly the assembly's own name is removed: a component under any other prefix (sub-1/pin-1) is not top-level and never matches.
5903         If InStr(label, "/") > 0 Then
5904             If AssemblyOwnPrefix(Left$(label, InStr(label, "/") - 1), assemblyName) And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)
        End If
5906         size = Len(label)
5907         Do While size > 0
5908             If Mid$(label, size, 1) Like "#" Then
5909                 size = size - 1
            Else
5911                 Exit Do
            End If
        Loop
5914         If size > 0 And size < Len(label) Then
5915             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
5917         which = -1
5918         For k = 0 To UBound(components)
5919             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
5921         If which >= 0 Then
5922             box = components(which)
5923             label = CStr(components(which)(0))
5924             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
    BudgetCheck
5927             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
5928             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
5929             Set mine = New Collection
5930             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
    BudgetCheck
5933             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
5934             real = ComponentTransform(component)
5935             planSource = "component transform "
5936             If IsArray(real) Then
5937                 planned = real
            Else
5939                 planSource = "planned placement "
5940                 planned = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, CDbl(box(3)(0)), CDbl(box(3)(1)), CDbl(box(3)(2)), 1#)
            End If
5942             moved = False
5943             matrix = Empty
5944             If Not TransformIsIdentity(planned) Then
5945                 If ComponentFits(mine, box, planned) Then
5946                     matrix = planned
5947                     moved = True
5948                     frameText = planSource & TransformText(planned)
                End If
            End If
5951             If Not IsArray(matrix) Then
5952                 matrix = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#)
5953                 frameText = "identity"
5954                 If Not TransformIsIdentity(planned) Then frameText = "identity (the " & planSource & TransformText(planned) & " did not bring the points into the box)"
5955                 If Not ComponentFits(mine, box, matrix) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
5957             If moved Then
5958                 RecordMitigation "drawing-assembly-edges-part-space", True, True
5959                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
5961             Set outlines = New Collection
5962             If silhouettes Then
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
    BudgetCheck
5965                 rawOutlines = view.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge)
5966                 If IsArray(rawOutlines) Then
5967                     Set outline = New Collection
5968                     AddSilhouetteRecords outline, rawOutlines
5969                     For Each record In outline
5970                         Set one = New Collection
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
5973                         one.Add record
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
5976                         If ComponentFits(one, box, matrix) Then outlines.Add record
                    Next record
                End If
            End If
5980             For Each record In outlines
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
5983                 mine.Add record
            Next record
5985             For Each record In mine
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
    BudgetCheck
5988                 record("askedComponent") = CStr(component.Name2)
5989                 record("edgeCount") = UBound(raw) - LBound(raw) + 1
5990                 record("edgeFrame") = frameText
5991                 record("p0") = TransformPoint(matrix, record("p0"))
5992                 If record("kind") = "line" Then record("p1") = TransformPoint(matrix, record("p1"))
5993                 If record("kind") = "circle" Then
5994                     axis = TransformDirection(matrix, record("axis"))
5995                     record("axis") = axis
5996                     record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(axis(0)), CDbl(axis(1)), CDbl(axis(2)), CDbl(record("raw")(6)))
                End If
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
    BudgetCheck
6000                 found.Add record
            Next record
        End If
    Next component
6004     For k = 0 To UBound(components)
6005         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingMissPoint(ByVal point As Variant) As String
6010     DrawingMissPoint = NumberList(Array(CDbl(point(0)) * 1000#, CDbl(point(1)) * 1000#, CDbl(point(2)) * 1000#))
End Function

Private Function DrawingMiss(ByVal view As Object, ByVal records As Collection, ByVal valueMm As Double) As String
    Dim record As Object, counts As Object, outlineTotal As Object, outlineSeen As Object, text As String, component As String, sampled As Long, isOutline As Boolean
6015     Set counts = CreateObject("Scripting.Dictionary")
6016     Set outlineTotal = CreateObject("Scripting.Dictionary")
6017     Set outlineSeen = CreateObject("Scripting.Dictionary")
6018     For Each record In records
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6021         If record.Exists("silhouette") Then
6022             component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6025             If Not outlineTotal.Exists(component) Then outlineTotal(component) = 0
6026             outlineTotal(component) = outlineTotal(component) + 1
        End If
    Next record
    stepLabel = currentIdentity & ": DrawingMiss GetName2"
    BudgetCheck
6031     text = "drawing: miss " & NumberList(Array(valueMm)) & ": " & view.GetName2()
6032     For Each record In records
6033         component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6036         isOutline = record.Exists("silhouette")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6039         If Not counts.Exists(component) Then
6040             counts(component) = 0
6041             text = text & "; (" & component & ") " & CStr(record("edgeCount")) & " edges, frame " & record("edgeFrame") & ": "
        End If
    stepLabel = currentIdentity & ": DrawingMiss Exists"
    BudgetCheck
6045         If isOutline And Not outlineSeen.Exists(component) Then
6046             outlineSeen(component) = 0
6047             text = text & "; " & CStr(outlineTotal(component)) & " silhouette edges: "
        End If
6049         If sampled < 8 Then
6050             sampled = sampled + 1
6051             If isOutline Then
6052                 If outlineSeen(component) > 0 Then text = text & "; "
            ElseIf counts(component) > 0 Then
6054                 text = text & "; "
            End If
6056             text = text & DrawingMissPoint(record("model0"))
6057             If record("kind") = "line" Then text = text & "-" & DrawingMissPoint(record("model1"))
        End If
6059         If isOutline Then
6060             outlineSeen(component) = outlineSeen(component) + 1
        Else
6062             counts(component) = counts(component) + 1
        End If
    Next record
6065     DrawingMiss = text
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
6077     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
    BudgetCheck
6080     matrix = view.ModelToViewTransform.ArrayData
6081     drop = ViewDrop(view)
6082     Set found = New Collection
6083     If IsArray(components) Then
6084         AddAssemblyEdges view, components, found, assemblyName, silhouettes
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
    BudgetCheck
6088         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
6089         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
6090         AddEdgeRecords found, raw
6091         If silhouettes Then
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
    BudgetCheck
6094             rawOutlines = view.GetVisibleEntities2(Nothing, swViewEntityType_SilhouetteEdge)
6095             If IsArray(rawOutlines) Then AddSilhouetteRecords found, rawOutlines
        End If
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
    BudgetCheck
6100     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
6101     chosen = -1
6102     For convert = 0 To 1
6103         ok = True
6104         For Each record In found
6105             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
6106             If record("kind") = "line" Then
6107                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
6110         If ok Then
6111             chosen = convert
6112             Exit For
        End If
    Next convert
6115     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
6116     spaceName = IIf(chosen = 0, "model", "view")
6117     For Each record In found
6118         record("model0") = RecordPoint(record, "p0", chosen, matrix)
6119         If record("kind") = "line" Then record("model1") = RecordPoint(record, "p1", chosen, matrix)
    stepLabel = currentIdentity & ": DrawingEdges Exists"
    BudgetCheck
6122         If Not record.Exists("edgeCount") Then
6123             record("edgeCount") = UBound(raw) - LBound(raw) + 1
6124             record("edgeFrame") = IIf(chosen = 0, "identity", "view inverse")
6125             record("askedComponent") = ""
        End If
6127         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
6128         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
6129         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
6132             axis = record("axis")
6133             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
6135             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
6136             If Abs(size - 1#) > 0.000001 Then
6137                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
6139                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
6141                 record("faceOn") = 0
            Else
6143                 record("faceOn") = -1
            End If
6145             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
6148     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
6154     For Each record In records
6155         If record("kind") = "line" Then
6156             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
6157                 Set PlanSingle = record
6158                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
6167     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
    BudgetCheck
6170     For Each key In record.Keys
6171         If IsObject(record(key)) Then
6172             Set copy(key) = record(key)
        Else
6174             copy(key) = record(key)
        End If
    Next key
6177     copy("rung") = rung
6178     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
6184     For Each record In records
6185         If record("kind") = "circle" Then
6186             If record("faceOn") = 1 Then
6187                 centre = record("a")
6188                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
6190                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
6191                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
6201     For Each record In records
6202         If record("kind") = "line" Then
6203             a = record("a")
6204             b = record("b")
6205             runX = b(0) - a(0)
6206             runY = b(1) - a(1)
6207             size = Sqr(runX * runX + runY * runY)
6208             If size > 0.000000001 Then
6209                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
6210                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
6211                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
6212                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
6213                         Set PlanLine = record
6214                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
6225     For Each record In records
6226         If record("kind") = "circle" Then
6227             If NearFlat(record("a"), point) Then
6228                 Set PlanReference = record
6229                 Exit Function
            End If
        End If
    Next record
6233     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
6240     For Each record In records
6241         If record("kind") = "circle" Then
6242             If record("faceOn") = 0 Then
6243                 centre = record("a")
6244                 axisFlat = record("flatAxis")
6245                 runX = point(0) - centre(0)
6246                 runY = point(1) - centre(1)
6247                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
6249                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
6250                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
6261     dx = second(0) - first(0)
6262     dy = second(1) - first(1)
6263     length = Sqr(dx * dx + dy * dy)
6264     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
6265     Set lineRecord = PlanSingle(records, first, second)
6266     If Not lineRecord Is Nothing Then
6267         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6270         DimensionPlan.Add lineRecord
6271         Exit Function
    End If
6273     Set one = PlanReference(records, first, dx / length, dy / length)
6274     Set two = PlanReference(records, second, dx / length, dy / length)
6275     If Not one Is Nothing And Not two Is Nothing Then
6276         If Not one Is two Then
6277             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6280             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6283             DimensionPlan.Add two
6284             Exit Function
        End If
    End If
6287     Set lineRecord = PlanDiameter(records, first, second, length)
6288     If Not lineRecord Is Nothing Then
6289         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6292         DimensionPlan.Add lineRecord
6293         Exit Function
    End If
6295     Set one = PlanRim(records, first, dx / length, dy / length)
6296     Set two = PlanRim(records, second, dx / length, dy / length)
6297     If one Is Nothing And two Is Nothing Then Exit Function
6298     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
6299     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
6300     If one Is Nothing Or two Is Nothing Then Exit Function
6301     If one("entity") Is two("entity") Then Exit Function
6302     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6305     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
    BudgetCheck
6308     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
6312     On Error GoTo Failed
6313     Pick entity, appendSelection, 0
6314     TryPick = True
6315     Exit Function
Failed:
6317     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String, picked As Boolean
6323     For Each record In plan
6324         If Len(kinds) > 0 Then kinds = kinds & "+"
6325         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
    BudgetCheck
6329     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
    BudgetCheck
6332     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
    BudgetCheck
6335     doc.ClearSelection2 True
6336     Set pickView = view
6337     i = 0
6338     For Each record In plan
6339         picked = False
    stepLabel = currentIdentity & ": AddDrawingDimension Exists"
    BudgetCheck
6342         If Not record.Exists("silhouette") Then picked = TryPick(record("entity"), i > 0)
6343         If Not picked Then
6344             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
    BudgetCheck
6347             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
6348             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
6350         i = i + 1
    Next record
6352     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
    BudgetCheck
6355     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
    BudgetCheck
6358     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
    BudgetCheck
6361     Set display = doc.AddDimension2(textX, textY, 0#)
6362     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
    BudgetCheck
6365     Set dimensionValue = display.GetDimension2(0)
6366     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
    BudgetCheck
6369     measured = dimensionValue.SystemValue / 0.001
6370     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
    BudgetCheck
6373     doc.ClearSelection2 True
6374     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
6380     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
    BudgetCheck
6383     Set view = drawingInterface.GetFirstView()
6384     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
    BudgetCheck
6387         Set display = view.GetFirstDisplayDimension5()
6388         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
    BudgetCheck
6391             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
6392             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
    BudgetCheck
6395             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
    BudgetCheck
6398             If seen.Exists(key) Then
6399                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
    BudgetCheck
6403                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
    BudgetCheck
6407             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
    BudgetCheck
6411         Set view = view.GetNextView()
    Loop
6413     For i = LBound(expected) To UBound(expected)
6414         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
    BudgetCheck
6417         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
6418         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
    BudgetCheck
6421             seen.Remove key
        Else
6423             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
    BudgetCheck
6428     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
6429     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
    BudgetCheck
6437     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
    BudgetCheck
6440     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
6441     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
    BudgetCheck
6444     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
6445     If Err.Number = 0 Then SaveFile path
6446     failureNumber = Err.Number
6447     failure = Err.Description
6448     failingStep = stepLabel
6449     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
    BudgetCheck
6452     app.SetUserPreferenceIntegerValue swDxfVersion, previous
6453     stepLabel = failingStep
6454     On Error GoTo 0
6455     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
6456     stepLabel = currentIdentity & ": DXF file check"
6457     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
    BudgetCheck
6460     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
    BudgetCheck
6463     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
    BudgetCheck
6466     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
