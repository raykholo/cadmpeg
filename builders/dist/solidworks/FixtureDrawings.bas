Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.11.30.2 (the drawings package). It opens the parts read-only and never writes into that folder.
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
Private Const swDocASSEMBLY As Long = 2
Private Const swOpenDocOptions_Silent As Long = 1
Private Const swDocPART As Long = 1
Private Const swViewEntityType_Edge As Long = 1
Private Const swDxfVersion As Long = 0
Private Const swDxfFormat_R2000 As Long = 3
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
' Fixture Builder version 2026.11.30.2 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.30.2"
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
125     On Error GoTo Fatal
126     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
129     target = PackageOutputRoot()
130     finalMessage = PersonalPathReason(target)
131     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
133     Set app = Application.SldWorks
134     Set fs = CreateObject("Scripting.FileSystemObject")
135     runFolder = PackageNewestRun(target)
136     If Not IsUnattended() Then
137         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
139     runFolder = Trim$(runFolder)
140     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
141         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
143     If Len(runFolder) = 0 Then
144         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
145         Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
148     finalMessage = PackageRunFolderReason(runFolder)
149     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
151     If Not fs.FolderExists(runFolder) Then
152         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
153         GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
156     chosenFolder = runFolder
157     hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)
158     runFolder = PackageDescend(chosenFolder, descendNote, hideNames)
159     If Len(descendNote) > 0 Then
160         finalMessage = PackageRunFolderReason(runFolder)
161         If Len(finalMessage) > 0 Then GoTo Cleanup
        ' A personal run: no folder name in the log.
163         If Not hideNames Then
164             If Len(PersonalWhy(runFolder, True)) > 0 Then runFolder = PackageDescend(chosenFolder, descendNote, True)
        End If
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
169     finalMessage = PackageRunFolderNotice(runFolder, personalNote)
170     If Len(finalMessage) > 0 Then GoTo Cleanup
171     finalMessage = PackageTemplateRefusal()
172     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
174     noticeNote = NoticeStep(False)
175     If Len(noticeNote) = 0 Then
176         finalMessage = "Canceled at the user name notice. Nothing was drawn."
177         GoTo Cleanup
    End If
179     For i = 2 To 5
180         rbStatus(i) = ""
    Next i
182     sweepEmptied = ""
183     privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
184     Set nameHolds = CreateObject("Scripting.Dictionary")
185     Set nameFound = CreateObject("Scripting.Dictionary")
186     namesAllowed = False
187     privateKept = False
188     privateCount = 0
189     privateIds = ""
190     privateStuck = ""
191     sweepEmptiedCount = 0
192     sweepListFailed = False
193     sweepAnsiSkipped = False
194     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
196     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
197     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
199     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
201     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
202     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
204     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
206     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
207     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
209     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
211     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
212     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
214     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
216     revision = app.RevisionNumber()
217     pieces = Split(revision, ".")
218     swMajor = CLng(pieces(0))
219     version = CStr(CLng(pieces(0)) + 1992)
220     build = "0"
221     If UBound(pieces) > 0 Then
222         build = pieces(1)
223         For i = 2 To UBound(pieces)
224             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
228     EnsureFolder fs, target
229     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
231     folder = fs.BuildPath(target, outName)
232     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
234     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
235         attempt = attempt + 1
236         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
238         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
241     fs.CreateFolder folder
242     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
244     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
246     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder)) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
247     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
248     If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
249     If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
250     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
251     For i = 0 To PackageCount() - 1
252         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
255     NameFinish folder
256     If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
257     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
259     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
260     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
261     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
263     swept = True
264     sweepNotes = PrivacySweep(folder)
265     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
266     zipMade = False
267     If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)        ' a folder that could not be checked, or that still holds a private file, is never zipped
268     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
270     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
271     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
272     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
274     AppendLog folder, "setup", "finish", 0, 0, finishText
275     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
278     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
279     On Error Resume Next
280     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
281     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
282     Resume Cleanup
Cleanup:
284     On Error Resume Next
285     Err.Clear
286     If Len(scanTempDir) > 0 Then ScanTempRemove scanTempDir
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
288     If Len(folder) > 0 And Not swept Then
289         swept = True
290         sweepNotes = PrivacySweep(folder)
291         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
293     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
295     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
296     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
297     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
299     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
300     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
301     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
303     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
304     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
305     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
307     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
308     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
309     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
311     If Len(finalMessage) > 0 Then
312         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
314         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
316             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
319             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
321         Err.Clear
322         MsgBox PrivacyScrub(finishText), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
330     rootFolder = OUTPUT_FOLDER
331     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
332     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
333     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
339     If Not DriveRooted(runFolder) Then
340         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
348     note = ""
349     why = PersonalWhy(runFolder, True)
350     If Len(why) = 0 Then Exit Function
351     If IsUnattended() Then
352         note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
354         note = "run folder: personal (" & why & "); drawing anyway on OK"
355         Exit Function
    Else
357         note = "run folder: personal (" & why & "); cancelled"
    End If
359     PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
364     PackageCheckScope = "output folder and run folder"
365     If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageModelName() As String
    ' The assembly's own name (its file name without the extension): the one prefix a component name may carry and still be top-level.
    Dim fs As Object
371     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageModelName GetBaseName"
373     PackageModelName = fs.GetBaseName(packagePart)
End Function

Private Function PackageModelFiles() As Variant
    ' The model file names the drawings need, one each (a model two drawings share counts once).
    Dim names() As String, total As Long, i As Long, k As Long, fileName As String, seen As Boolean
379     ReDim names(0 To PackageCount() - 1)
380     For i = 0 To PackageCount() - 1
381         fileName = PackageModel(i) & PackageExtension(i)
382         seen = False
383         For k = 0 To total - 1
384             If names(k) = fileName Then seen = True
        Next k
386         If Not seen Then
387             names(total) = fileName
388             total = total + 1
        End If
    Next i
391     ReDim Preserve names(0 To total - 1)
392     PackageModelFiles = names
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, names As Variant, i As Long
398     Set fs = CreateObject("Scripting.FileSystemObject")
399     names = PackageModelFiles()
400     For i = 0 To UBound(names)
    stepLabel = currentIdentity & ": PackageHeldCount FileExists"
402         If fs.FileExists(folderPath & "\" & CStr(names(i))) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String, ByVal hide As Boolean) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String, shownOwn As String, shownInner As String
411     note = ""
412     PackageDescend = runFolder
413     If PackageHeldCount(runFolder) > 0 Then Exit Function
414     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageDescend GetFileName"
416     ownName = fs.GetFileName(runFolder)
    stepLabel = currentIdentity & ": PackageDescend GetFolder"
418     For Each child In fs.GetFolder(runFolder).SubFolders
        ' A junction or symbolic link (a reparse point) is never descended into.
    stepLabel = currentIdentity & ": PackageDescend Attributes"
421         If (child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1) Then
422             matches = matches + 1
423             Set found = child
        End If
    Next child
426     If matches <> 1 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Path"
428     If PackageHeldCount(found.Path) = 0 Then Exit Function
429     shownOwn = ownName
    stepLabel = currentIdentity & ": PackageDescend Name"
431     shownInner = found.Name
432     If hide Then
433         shownOwn = "(personal, name not logged)"
434         shownInner = "(personal, name not logged)"
    End If
    stepLabel = currentIdentity & ": PackageDescend Name"
437     If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
438         note = "run folder: " & shownOwn & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
440         note = "run folder: " & shownOwn & " holds no part files but one folder, " & shownInner & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    stepLabel = currentIdentity & ": PackageDescend Path"
443     PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String, names As Variant
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
450     Set fs = CreateObject("Scripting.FileSystemObject")
451     names = PackageModelFiles()
452     For i = 0 To UBound(names)
453         fileName = CStr(names(i))
    stepLabel = currentIdentity & ": PackageHoldsText FileExists"
455         If fs.FileExists(folderPath & "\" & fileName) Then
456             heldCount = heldCount + 1
457             If Len(held) > 0 Then held = held & ", "
458             held = held & fileName
        End If
460         If i < 2 Then wanted = wanted & fileName & ", "
    Next i
462     shown = held
463     If heldCount = 0 Then shown = wanted & "..."
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
465     folderCount = fs.GetFolder(folderPath).SubFolders.Count
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
467     otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
468     folderNoun = " folders"
469     If folderCount = 1 Then folderNoun = " folder"
470     fileNoun = " other files"
471     If otherCount = 1 Then fileNoun = " other file"
472     PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(UBound(names) + 1) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
478     On Error Resume Next
479     path = ResolveTemplate("drawing")
480     Err.Clear
481     On Error GoTo 0
482     If Len(path) > 0 Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
488     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
490     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
492     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
494         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
495             If best Is Nothing Then
496                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
498                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
503     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String, fs As Object
508     Set fs = CreateObject("Scripting.FileSystemObject")
509     noun = "drawings"
510     If total = 1 Then noun = "drawing"
511     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
513     If privateCount > 0 Then
    stepLabel = currentIdentity & ": FinishMessage GetBaseName"
515         counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing", " drawings") & " (" & privateIds & ") " & IIf(privateCount = 1, "is", "are") & " in the folder " & fs.GetBaseName(zipPath) & "-private, in the shared Public Documents folder, which other users of this computer can read; " & _
            IIf(privateCount = 1, "it is", "they are") & " not in the zip and not published. " & IIf(privateCount = 1, "It carries", "They carry") & " a personal name or path (the run folder is personal, as you agreed)."
    End If
518     If Not privateRun Then counts = Replace(counts, "(the run folder is personal, as you agreed)", "(see the privacy option lines)")
519     counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
520     If Len(privateStuck) > 0 Then
521         FinishMessage = counts & vbLf & "The zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): " & privateStuck & "; nothing was sent."
    ElseIf sweepListFailed Then
523         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent."
    ElseIf zipMade And privateCount > 0 And made = privateCount Then
525         FinishMessage = counts & vbLf & "Nothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send:" & vbLf & zipPath
    ElseIf zipMade Then
527         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
529         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
536     channel = FreeFile
537     Open folder & "\FixtureDrawings.log" For Append As #channel
538     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
541     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
550     On Error GoTo Failed
551     Set doc = Nothing
552     Set loadedDocs = Nothing
553     privateKept = False
554     attemptErrorsSaved = False
555     started = Timer
556     identity = PackageId(index)
557     currentIdentity = identity
558     currentFolder = folder
559     Set mitigations = CreateObject("Scripting.Dictionary")
560     Set primaryFailures = CreateObject("Scripting.Dictionary")
561     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
562     apiInputs = "": callInputs = ""
563     stepLabel = identity & ": preflight"
564     status = "failed"
565     files = "[]"
566     Set fs = CreateObject("Scripting.FileSystemObject")
567     Select Case PackageState(index)
        Case 1
569             status = "not_scripted"
570             message = PackageReason(index)
        Case Else
572             If major < 26 Then
573                 status = "not_scripted"
574                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
576                 status = "skipped"
577                 message = "the part file is not in this folder"
            Else
579                 AttemptPackage index, folder
580                 status = "ok"
581                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
582                 If privateRun Then
583                     NameHold identity & ".slddrw", "run folder held user name / profile folder", PersonalNameList(packageFolder)
584                     NameHold identity & ".pdf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
585                     NameHold identity & ".dxf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                End If
            End If
    End Select
589     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
592     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
593     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
594     status = "failed"
595     files = "[]"
596     Resume Finished
Finished:
598     On Error GoTo CleanupFailed
599     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
601         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
603         app.CloseDoc doc.GetTitle()
    End If
605     Set doc = Nothing
606     If Not loadedDocs Is Nothing Then
607         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
609             app.CloseDoc CStr(title)
        Next title
    End If
612     Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
614     If status <> "ok" Then
615         removeFailed = PackageRemoveFiles(folder, identity)
616         If Len(removeFailed) > 0 Then
617             AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
618             If privateRun Or privateKept Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed         ' still in the zipped folder: no zip
619             If Len(message) > 0 Then message = message & "; then "
620             message = message & "removing the files failed: " & removeFailed
621             files = "[]"
        End If
    End If
624     On Error GoTo ReportFailed
625     elapsed = Timer - started
626     If elapsed < 0 Then elapsed = elapsed + 86400#
627     PackageRow identity, status, message, files, version, build, elapsed
628     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
629     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
632     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    ' A row that already has an error keeps it; the close failure is added after it, never in its place.
634     If Len(message) > 0 Then
635         message = message & "; then closing failed: " & failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    Else
637         message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    End If
639     status = "failed"
640     files = "[]"
641     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
644     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub NamePrivateCount(ByVal identity As String)
648     privateCount = privateCount + 1
649     privateIds = privateIds & IIf(Len(privateIds) > 0, ", ", "") & identity
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
654     priorRows = resultRows
655     If Len(priorRows) > 0 Then priorRows = priorRows & ","
656     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""setup"":{""name_opt_in"":" & IIf(namesAllowed, "true", "false") & "},""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "" & "}"
660     resultRows = priorRows & resultRow
661     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
667     Set fs = CreateObject("Scripting.FileSystemObject")
668     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
670         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
672         If fs.FileExists(path) Then
    stepLabel = currentIdentity & ": PackageRemoveFiles Exists"
674             If nameHolds.Exists(identity & CStr(extension)) Then
675                 privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & identity & CStr(extension)
676                 GoTo KeepHeldFile
            End If
678             On Error Resume Next
679             Err.Clear
    stepLabel = currentIdentity & ": PackageRemoveFiles DeleteFile"
681             fs.DeleteFile path
682             If Err.Number <> 0 Then
683                 If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
684                 PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
685                 Err.Clear
            End If
687             On Error GoTo 0
        End If
KeepHeldFile:
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
698     identity = currentIdentity
699     Set loadedDocs = New Collection
700     Set fs = CreateObject("Scripting.FileSystemObject")
701     template = ResolveTemplate("drawing")
702     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
704     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
705     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
706     Require model, "The drawing model could not be opened"
707     Set packageModelDoc = model
    stepLabel = currentIdentity & ": AttemptPackage Add"
709     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
711     Set doc = app.NewDocument(template, 0, 0#, 0#)
712     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
714     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
716     attemptOldErrors = doc.ShowFeatureErrorDialog
717     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
719     doc.ShowFeatureErrorDialog = False
720     BuildPackage index
721     PackageFinish
722     BlankProperties
723     BuildPackageTitle index
724     native = identity & ".slddrw"
725     pdfFile = identity & ".pdf"
726     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
728     SaveFile fs.BuildPath(folder, native)
729     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
731     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
733     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
734     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
736     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
741     stepLabel = currentIdentity & ": " & kind & " file check"
742     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
744     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
746     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
748     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
752     packagePart = packageFolder & "\" & partFile
753     packageComponents = Empty
754     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
755     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
756     Set packageViews = CreateObject("Scripting.Dictionary")
757     Set packageRecords = CreateObject("Scripting.Dictionary")
758     Set packageDrops = CreateObject("Scripting.Dictionary")
759     Set packageSpaces = CreateObject("Scripting.Dictionary")
760     Set packageTitle = CreateObject("Scripting.Dictionary")
761     packageOrder = ""
762     packageDimCount = 0
763     packageRatioN = 1#
764     packageRatioD = 1#
765     packageSheetW = 0.297
766     packageSheetH = 0.21
767     packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
772     packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
780     Set fs = CreateObject("Scripting.FileSystemObject")
781     On Error Resume Next
    stepLabel = currentIdentity & ": PackageBomTemplate GetExecutablePath"
783     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": PackageBomTemplate GetExtensionName"
785     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": PackageBomTemplate BuildPath"
787     candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    stepLabel = currentIdentity & ": PackageBomTemplate FileExists"
789     found = fs.FileExists(candidate)
790     If Err.Number <> 0 Then
791         found = False
792         Err.Clear
    End If
794     On Error GoTo 0
795     If found Then
796         If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
797             AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
798             found = False
        End If
    End If
801     If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
802     PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
811     Set fs = CreateObject("Scripting.FileSystemObject")
812     Set baseView = packageViews("base")
813     x = fractionX * packageSheetW
814     y = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackagePartsList Name"
816     configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
817     template = PackageBomTemplate()
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
819     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackagePartsList GetName2"
821     callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": PackagePartsList SelectByID2" & " " & apiInputs & " " & callInputs
823     If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    stepLabel = currentIdentity & ": PackagePartsList InsertBomTable4"
825     Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
827     doc.ClearSelection2 True
828     Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
829     Set tableAnnotation = bomResult
830     Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
831     PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
837     If Len(text) = 0 Or Len(text) > 9 Then Exit Function
838     For i = 1 To Len(text)
839         If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
841     PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
847     text = Trim$(text)
848     opens = InStr(text, "<")
849     Do While opens > 0
850         closes = InStr(opens, text, ">")
851         If closes = 0 Then Exit Do
852         text = Left$(text, opens - 1) & Mid$(text, closes + 1)
853         opens = InStr(text, "<")
    Loop
855     text = LCase$(Trim$(text))
856     If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
857     PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    stepLabel = currentIdentity & ": PackagePartsListCheck RowCount"
867     rowCount = CLng(tableAnnotation.RowCount)
    stepLabel = currentIdentity & ": PackagePartsListCheck ColumnCount"
869     columnCount = CLng(tableAnnotation.ColumnCount)
870     header = -1
871     nameColumn = -1
872     quantityColumn = -1
873     For r = 0 To rowCount - 1
874         For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
876             cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
877             If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
878                 header = r
879                 quantityColumn = c
            End If
        Next c
    Next r
883     If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
884     For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
886         cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
887         If Len(headerText) > 0 Then headerText = headerText & " | "
888         headerText = headerText & cell
889         If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
891     If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
892     count = rowCount - 1
893     If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
894     ReDim names(count - 1)
895     ReDim quantities(count - 1)
896     ReDim used(count - 1)
897     i = 0
898     For r = 0 To rowCount - 1
899         If r <> header Then
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
901             names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
903             quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
904             If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
905             quantities(i) = CLng(quantityText)
906             If Len(got) > 0 Then got = got & ", "
907             got = got & names(i) & " " & CStr(quantities(i))
908             i = i + 1
        End If
    Next r
911     For k = 0 To UBound(rows)
912         matched = False
913         For i = 0 To count - 1
914             If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
915                 used(i) = True
916                 matched = True
917                 Exit For
            End If
        Next i
920         If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
922     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
929     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
931     values = sheetObject.GetProperties2()
932     If Err.Number <> 0 Then
933         Err.Clear
934         Exit Function
    End If
936     On Error GoTo 0
937     If Not IsArray(values) Then Exit Function
938     first = LBound(values)
939     If UBound(values) - first < 6 Then Exit Function
940     same = False
941     If UBound(values) - first >= 7 Then same = values(first + 7)
942     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
948     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
950     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
951     If found = wanted Then Exit Sub
952     mitigation = "drawing-" & what & "-set"
953     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
955     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
957     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
958     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
959     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
960     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
965     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
967     Set sheetObject = drawingInterface.GetCurrentSheet()
968     Require sheetObject, "The new drawing has no current sheet"
969     Set packageSheetObject = sheetObject
970     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
971     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
972     properties = PackageSheetProperties(sheetObject)
973     If paper >= 0 Then
974         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
975         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
976         If CLng(properties(0)) <> paper Then
977             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
980             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
981             properties = PackageSheetProperties(sheetObject)
982             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
983             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
984             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
987     If Not IsEmpty(properties) Then
988         packageSheetW = CDbl(properties(5))
989         packageSheetH = CDbl(properties(6))
    End If
991     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
993     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
994     packageRatioN = numerator
995     packageRatioD = denominator
996     properties = PackageSheetProperties(sheetObject)
997     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
999         RecordMitigation "drawing-sheet-scale-from-views", True, True
1000         packageScalePending = True
1001         text = "unknown"
    Else
1003         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
1004         text = CStr(CBool(properties(4)))
    End If
1006     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
1012     wanted = packageRatioN / packageRatioD
1013     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1015     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
1017         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
1019         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1021         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1023         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
1024         If ownD = 0 Then
1025             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
1027             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
1030     If packageScalePending Then
1031         packageScalePending = False
1032         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
1039     doc.ClearSelection2 True
1040     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
1042     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
1043     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
1045     doc.ClearSelection2 True
1046     PackageCheckScale created, what, ownN, ownD
1047     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
1052     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
1054     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
1056     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
1058     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
1060     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
1061     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
1063     doc.ClearSelection2 True
1064     PackageCheckScale created, what, 0#, 0#
1065     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
1070     On Error Resume Next
1071     PackageViewAxis = ViewDrop(view)
1072     If Err.Number <> 0 Then
1073         PackageViewAxis = -1
1074         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
1079     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
1084     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1086     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
1088     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
1090     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1092     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
1099     matrix = view.ModelToViewTransform.ArrayData
1100     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
1104     If PackageViewAxis(view) <> axisIndex Then Exit Function
1105     If signValue <> 0 Then
1106         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
1108     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
1113     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
1114     found = PackageViewAxis(created)
1115     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
1118     matrix = created.ModelToViewTransform.ArrayData
1119     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
1120     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
1121     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
1122     Set packageViews("base") = created
1123     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
1125     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
1130     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
1131     found = PackageViewAxis(created)
1132     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
1134         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1136         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
1137         PackageDeleteView created
1138         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
1139         found = PackageViewAxis(created)
1140         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
1141         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
1143     Set packageViews(direction) = created
1144     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1146     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
1151     If numerator * packageRatioD <> denominator * packageRatioN Then
1152         ownN = numerator
1153         ownD = denominator
    End If
1155     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
1157     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
1158     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
1159     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
1161     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
1167     On Error Resume Next
1168     Set PackageTryPlan = DimensionPlan(records, first, second)
1169     failureNumber = Err.Number
1170     failure = Err.Description
1171     Err.Clear
1172     On Error GoTo 0
1173     If failureNumber <> 0 Then
1174         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
1175         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
1183     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
1185         If plan(k).Exists("rung") Then
1186             PackageRung = plan(k)("rung")
1187             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
1195     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
1197     Set display = view.GetFirstDisplayDimension5()
1198     Do While Not display Is Nothing
1199         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
1201         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
1204     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
1205     failure = Err.Number
1206     Err.Clear
1207     On Error GoTo 0
1208     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
1214     index = packageDimCount
1215     packageDimCount = packageDimCount + 1
1216     If index = 0 Then
1217         ReDim packageValues(0)
    Else
1219         ReDim Preserve packageValues(index)
    End If
1221     packageValues(index) = valueMm
1222     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
1223     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
1224     labels = Split(packageOrder, ",")
1225     For k = 0 To UBound(labels)
1226         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
1228         If Not packageRecords.Exists(key) Then
1229             Set activeView = packageViews(key)
1230             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1231             packageDrops(key) = drop
1232             packageSpaces(key) = spaceName
        End If
1234         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
1235         If Not plan Is Nothing Then
1236             chosen = key
1237             Exit For
        End If
    Next k
1240     If Len(chosen) = 0 And IsArray(packageComponents) Then
        ' A seating rim may be obscured by the other component: show hidden edges and ask again, never invent a reference.
1242         For k = 0 To UBound(labels)
1243             key = CStr(labels(k))
1244             Set activeView = packageViews(key)
    stepLabel = currentIdentity & ": PackageDimension SetDisplayMode3"
1246             If activeView.SetDisplayMode3(False, 1, False, False) Then
1247                 Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1248                 packageDrops(key) = drop
1249                 packageSpaces(key) = spaceName
1250                 Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, drop), FlatPoint(second, drop))
1251                 If Not plan Is Nothing Then
1252                     chosen = key
1253                     RecordMitigation "drawing-assembly-hidden-edges", True, True
1254                     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: hidden edges shown for the assembly dimension " & CStr(valueMm)
1255                     Exit For
                End If
            End If
        Next k
    End If
1260     If Len(chosen) = 0 Then
1261         For k = 0 To UBound(labels)
1262             key = CStr(labels(k))
1263             AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), packageRecords(key), valueMm)
        Next k
    End If
1266     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1267     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
1269     outline = activeView.GetOutline()
1270     rung = PackageRung(plan)
1271     If Len(rung) > 0 Then RecordMitigation rung, True, True
1272     On Error Resume Next
1273     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1274     failureNumber = Err.Number
1275     failure = Err.Description
1276     Err.Clear
1277     On Error GoTo 0
1278     If failureNumber <> 0 Then
1279         found = InStr(1, failure, "measured ", vbTextCompare)
1280         stopAt = 0
1281         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1283         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1284             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1286         Err.Raise failureNumber, , failure
    End If
1288     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1289     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
1293         For k = 1 To plan.Count
1294             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
1297         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1298         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
1301     For k = 0 To plan.Count - 1
1302         If k > 0 Then text = text & " + "
1303         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
1306     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1313     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1314     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1315     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1316     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1317     For a = 0 To 1
1318         For b = 0 To 1
1319             For c = 0 To 1
1320                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1321                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1325     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1331     first = LBound(matrix)
1332     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1333     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1334     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
1346     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
1348     matrix = source.ModelToViewTransform.ArrayData
1349     For i = 0 To 2
1350         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
1353     outline = source.GetOutline()
1354     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1355     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1356     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1357     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1358     If PackageBoxFits(matrix, outline) Then
1359         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1363         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
1365         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1366         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1367         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1368         matrix = fitted
1369         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1371     For side = 0 To 1
1372         For i = 0 To 2
1373             point(i) = middle(i)
        Next i
1375         point(cutAxis) = coordinate * 0.001
1376         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1377         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1379     If vertical Then
1380         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1381         firstX = endPoint(0)(0)
1382         secondX = endPoint(0)(0)
1383         firstY = bottomEdge - SECTION_MARGIN
1384         secondY = topEdge + SECTION_MARGIN
    Else
1386         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1387         firstX = leftEdge - SECTION_MARGIN
1388         secondX = rightEdge + SECTION_MARGIN
1389         firstY = endPoint(0)(1)
1390         secondY = endPoint(0)(1)
    End If
1392     placeX = fractionX * packageSheetW
1393     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
1395     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
1397     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1399     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
1401     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1402     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1404     readText = ""
1405     On Error Resume Next
1406     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
1408     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
1410     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
1412     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1413     If Err.Number <> 0 Then
1414         readText = ""
1415         Err.Clear
    End If
1417     On Error GoTo 0
1418     If Len(readText) = 0 Then
1419         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1421         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1424     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1426         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1428         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
1430         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1432         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1433         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
1436     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1437     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1439     doc.ClearSelection2 True
1440     PackageCheckScale created, "section", 0#, 0#
1441     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
1443     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
1445     Set sectionData = created.GetSection()
1446     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
1448     labelText = CStr(sectionData.GetLabel())
1449     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1450     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
1452     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1458     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1459     If Len(listing) = 0 Then listing = "no dimensions"
1460     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1466     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
1468     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
1470     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
1472     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1473         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1475     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1481     shown = False
1482     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
1484     Set titleBlock = packageSheetObject.TitleBlock
1485     If Err.Number <> 0 Then
1486         Err.Clear
1487         Set titleBlock = Nothing
    End If
1489     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1491         notes = titleBlock.GetNotes()
1492         If Err.Number <> 0 Then
1493             Err.Clear
1494             notes = Empty
        End If
    End If
1497     On Error GoTo 0
1498     If Not titleBlock Is Nothing Then
1499         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1501         For Each key In packageTitle.Keys
1502             found = False
1503             If IsArray(notes) Then
1504                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1506                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1509             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1513     For Each key In packageTitle.Keys
1514         If Len(names) > 0 Then names = names & ", "
1515         names = names & CStr(key)
    Next key
1517     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1519         RecordMitigation "title-block-property-only", True, True
1520         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1521         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1523         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1528     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1532     Select Case index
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
1547     Select Case index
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
1563     PackageExtension = ".sldprt"
1564     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1570     PackageDocType = swDocPART
1571     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1576     Select Case index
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
1591     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1596     Select Case index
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
1611     Select Case index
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
1626     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1627     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1628     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1629     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1630     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1631     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1632     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1633     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1634     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1635     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1636     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1637     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1641     PackageProperty "Title", "F04a drawing"
1642     PackageProperty "DrawnBy", "Fixture Builder"
1643     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1647     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1648     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1649     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1650     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1651     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1652     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1653     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1654     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1655     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1656     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1657     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1661     PackageProperty "Title", "D04a drawing"
1662     PackageProperty "DrawnBy", "Fixture Builder"
1663     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1667     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1668     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1669     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1670     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1671     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1672     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1673     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1674     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1675     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1676     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1677     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1678     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1682     PackageProperty "Title", "D06a drawing"
1683     PackageProperty "DrawnBy", "Fixture Builder"
1684     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1688     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1689     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1690     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1691     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1692     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1693     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1694     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1695     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1696     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1697     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1698     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1699     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1703     PackageProperty "Title", "P03a drawing"
1704     PackageProperty "DrawnBy", "Fixture Builder"
1705     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1709     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1710     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1711     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1712     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1713     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1714     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1715     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1716     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1717     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1718     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1719     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1720     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1724     PackageProperty "Title", "P03b drawing"
1725     PackageProperty "DrawnBy", "Fixture Builder"
1726     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1730     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1731     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1732     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1733     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1734     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1735     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1736     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1737     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1738     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1739     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1740     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1741     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1742     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1746     PackageProperty "Title", "P07a drawing"
1747     PackageProperty "DrawnBy", "Fixture Builder"
1748     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1752     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1753     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1754     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1755     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1756     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1757     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1758     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1759     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1760     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1761     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1762     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1766     PackageProperty "Title", "P08a drawing"
1767     PackageProperty "DrawnBy", "Fixture Builder"
1768     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1772     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1773     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1774     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1775     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1776     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1777     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1778     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1779     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1780     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1781     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1782     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1783     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1787     PackageProperty "Title", "P06a drawing"
1788     PackageProperty "DrawnBy", "Fixture Builder"
1789     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1793     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1794     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1795     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1796     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1797     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1798     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1799     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1800     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1801     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1802     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1803     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1804     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1808     PackageProperty "Title", "P06b drawing"
1809     PackageProperty "DrawnBy", "Fixture Builder"
1810     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
1814     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
1815     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
1816     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1817     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1818     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1819     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1820     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1821     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
1822     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
1823     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1824     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
1825     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
1826     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
1830     PackageProperty "Title", "F10a drawing"
1831     PackageProperty "DrawnBy", "Fixture Builder"
1832     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
    ' Only FIXTURE_UNATTENDED=1 (a queued run). SESSIONNAME is empty inside SolidWorks' VBA on a normal desktop (2026.11.29.1 field run),
    ' so it must never decide this; the name box has its own 120 s timeout to Cancel.
1838     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
1844     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
1846     parent = fs.GetParentFolderName(path)
1847     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
1849     fs.CreateFolder path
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
1863     On Error Resume Next
1864     If variable = "MYDOCUMENTS" Then
1865         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
1867         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
1868         If value = "%" & variable & "%" Then value = ""
    End If
1870     If Err.Number <> 0 Then value = ""
1871     Err.Clear
1872     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
1877     pub = Replace(EnvText("PUBLIC"), "/", "\")
1878     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
1879         pub = Left$(pub, Len(pub) - 1)
    Loop
1881     If Len(pub) = 0 Then
1882         result = "C:\FixtureBuilder"
    Else
1884         result = pub & "\Documents\FixtureBuilder"
    End If
1886     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
1890     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
1898     inside = (Len(user) >= 3)
1899     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
1900     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
1904     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
1910     If Len(needle) > 0 Then
1911         pos = InStr(1, text, needle, vbBinaryCompare)
1912         Do While pos > 0 And Not found
1913             before = ""
1914             after = ""
1915             If pos > 1 Then before = Mid$(text, pos - 1, 1)
1916             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
1917             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
1918             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
1921     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
1926     If Len(needle) > 0 Then hit = (part = needle)
1927     If Len(needle) > 0 And Not hit Then
1928         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
1930     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
1935     p = LCase$(Replace(Trim$(path), "/", "\"))
1936     Do While Len(p) > 0 And Right$(p, 1) = "\"
1937         p = Left$(p, Len(p) - 1)
    Loop
1939     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
1943     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
1948     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
1949     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
1953     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
1960     t = Trim$(path)
1961     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
1971     p = NormalPath(path)
1972     profile = NormalPath(EnvText("USERPROFILE"))
1973     names(0) = LCase$(EnvText("USERNAME"))
1974     names(1) = LeafOf(profile)
1975     machines(0) = LCase$(EnvText("COMPUTERNAME"))
1976     machines(1) = LCase$(EnvText("USERDOMAIN"))
1977     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
1978     roots(0) = NormalPath(EnvText("OneDrive"))
1979     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
1980     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
1981     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
1982     parts = Split(p, "\")
1983     If identity Then
1984         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
1986     If Len(why) = 0 And identity Then
1987         For k = 0 To 3
1988             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
1991     If Len(why) = 0 And identity Then
1992         For k = 0 To 1
1993             If Len(names(k)) > 0 Then
1994                 For i = 0 To UBound(parts)
1995                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
2000     If Len(why) = 0 And identity Then
2001         For k = 0 To 2
2002             For i = 0 To UBound(parts)
2003                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
2007     If Len(why) = 0 And identity Then
2008         For i = 0 To UBound(parts)
2009             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
2012     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
2013     If Len(why) = 0 Then
2014         For i = 0 To UBound(parts) - 1
2015             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
2020     If Len(why) = 0 Then
2021         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
2023     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
2028     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
2029     If Len(why) = 0 Then
2030         PersonalPathReason = ""
    Else
2032         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
2038     why = PersonalWhy(path, True)
2039     If Len(why) = 0 Then
2040         PersonalTemplateReason = ""
    Else
2042         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
2050     For i = 1 To Len(text)
2051         ch = Mid$(text, i, 1)
2052         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
2053         result = result & ch
    Next i
2055     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
2060     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
2066     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
2072     result = text
2073     If Len(needle) > 0 Then
2074         If NameInsideComponents(LCase$(needle)) Then
2075             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
2076             result = regex.Replace(result, "$1" & marker)
        Else
2078             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
2079             result = regex.Replace(result, "$1" & marker)
        End If
    End If
2082     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
2093     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
2094     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
2095     result = text
2096     Set regex = CreateObject("VBScript.RegExp")
2097     regex.Global = True
2098     regex.IgnoreCase = True
2099     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2100     result = regex.Replace(result, "$1<user>$2<path>")
2101     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
2102     result = regex.Replace(result, "$1<user>")
2103     roots(0) = EnvText("USERPROFILE")
2104     roots(1) = EnvText("OneDrive")
2105     roots(2) = EnvText("OneDriveCommercial")
2106     roots(3) = EnvText("MYDOCUMENTS")
2107     roots(4) = EnvText("OneDriveConsumer")
2108     For k = 0 To 4
2109         If Len(roots(k)) > 0 Then
2110             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2111             result = regex.Replace(result, "<user>$1<path>")
2112             regex.Pattern = RootPattern(roots(k))
2113             result = regex.Replace(result, "<user>")
        End If
    Next k
2116     names(0) = EnvText("USERNAME")
2117     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2119     If Len(names(1)) > Len(names(0)) Then
2120         swap = names(0)
2121         names(0) = names(1)
2122         names(1) = swap
    End If
2124     machines(0) = EnvText("COMPUTERNAME")
2125     machines(1) = EnvText("USERDOMAIN")
2126     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2127     For k = 0 To 1
2128         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2130     For k = 0 To 2
2131         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2133     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2134     result = regex.Replace(result, "$1<share>")
2135     PrivacyScrub = result
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2140     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2146     On Error Resume Next
2147     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
2149     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
2151     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2152     If Err.Number <> 0 Then ZipReady = False
2153     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2159     On Error Resume Next
2160     Set fs = CreateObject("Scripting.FileSystemObject")
2161     If fs.FileExists(errorFile) Then
2162         Set stream = fs.OpenTextFile(errorFile, 1)
2163         text = stream.ReadAll
2164         stream.Close
    End If
2166     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2167     If Len(text) > 300 Then text = Left$(text, 300)
2168     If Len(text) = 0 Then text = "no error text"
2169     ZipErrorHead = PrivacyScrub(text)
2170     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2176     On Error Resume Next
2177     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2179     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2181     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2182     Err.Clear
End Sub

Private Sub ScanTempRemove(ByVal tempDir As String)
    ' The per-run scan folder under the Windows temp folder holds only files the scan wrote: remove them, then the empty folder.
    ' Never a recursive folder delete; an error here is left to the caller's Err check.
    Dim fs As Object
2189     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempRemove FolderExists"
2191     If Not fs.FolderExists(tempDir) Then Exit Sub
    stepLabel = currentIdentity & ": ScanTempRemove GetFolder"
2193     If fs.GetFolder(tempDir).Files.Count > 0 Then fs.DeleteFile fs.BuildPath(tempDir, "*"), True
2194     RmDir tempDir
End Sub

Private Function ScanTempInFolder(ByVal folder As String) As Boolean
    Dim fs As Object, item As Object
2199     On Error GoTo Failed
2200     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
2202     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
2204         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    Next item
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
2207     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
2209         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    stepLabel = currentIdentity & ": ScanTempInFolder Path"
2211         If ScanTempInFolder(item.Path) Then ScanTempInFolder = True: Exit Function
    Next item
2213     Exit Function
Failed:
2215     ScanTempInFolder = True
End Function

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
2222     ZipRemoveOld folder
2223     quotedFolder = Replace(folder, "'", "''")
2224     quotedZip = Replace(folder & ".zip", "'", "''")
2225     quotedError = Replace(errorFile, "'", "''")
2226     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
2230     code = CreateObject("WScript.Shell").Run(command, 0, True)
2231     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
2233     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2241     On Error GoTo Failed
2242     zipPath = folder & ".zip"
2243     Set fs = CreateObject("Scripting.FileSystemObject")
2244     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
2246     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
2248     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
2250     stream.Close
2251     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2253     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2255     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2257     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
2259     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2260     started = Now
2261     lastSize = -1
2262     Do While DateDiff("s", started, Now) < 120
2263         pause = Timer + 0.25
2264         Do While Timer >= pause - 0.25 And Timer < pause
2265             DoEvents
        Loop
2267         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
2269         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
2271         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
2273             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2274             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
2276                 If innerSpace.Items.Count >= wanted And size > 22 Then
2277                     If size = lastSize Then steady = steady + 1 Else steady = 0
2278                     If steady >= 8 Then
2279                         complete = True
2280                         Exit Do
                    End If
                End If
            End If
        End If
2285         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2288     ZipWithShell = complete And ZipReady(zipPath)
2289     Exit Function
Failed:
2291     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2297     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
2299         If mitigations.Exists(CStr(itemName)) Then
2300             If Len(text) > 0 Then text = text & " "
2301             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2304     ZipMitigationLine = "mitigations: " & text
End Function

Private Function PrivateRunExtra(ByVal folder As String) As String
    ' "" when the folder holds exactly the files a personal run may zip (results.json, FixtureDrawings.log) and no subfolder; else the other names
    ' (names only), or "a folder that could not be listed".
    Dim fs As Object, item As Object, names As String, leaf As String
2311     On Error GoTo unreadable
2312     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2314     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2316         leaf = LCase$(CStr(item.Name))
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2318         If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name)
    Next item
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2321     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2323         names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name) & " (a folder)"
    Next item
2325     PrivateRunExtra = names
2326     Exit Function
unreadable:
2328     PrivateRunExtra = "a folder that could not be listed"
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String, extra As String
2337     zipPath = folder & ".zip"
2338     errorFile = folder & "-zip-error.txt"
2339     On Error Resume Next
2340     ZipRemoveOld folder
    ' A personal run (the drawings package, after OK): every drawing is private and was moved out, so the folder must hold exactly results.json and
    ' FixtureDrawings.log. Checked before every zip route (both Compress-Archive tries and the Shell.Application fallback zip the whole folder):
    ' anything else there, or a folder that cannot be listed, means no zip.
2344     If ScanTempInFolder(folder) Then
2345         AppendLog folder, "setup", "zip", 0, 0, "zip refused: scan temp in output folder"
2346         Exit Function
    End If
2348     If Len(privateStuck) > 0 Then Exit Function
2349     If privateRun And Not namesAllowed Then
2350         extra = PrivateRunExtra(folder)
2351         If Len(extra) > 0 Then
2352             AppendLog folder, "setup", "zip", 0, 0, "zip: not made: on a personal run the folder may hold only results.json and FixtureDrawings.log; it also holds " & extra
2353             privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & extra
2354             MakeZip = False
2355             Exit Function
        End If
    End If
2358     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
2359     Err.Clear
2360     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
2361     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
2363     app.CloseAllDocuments True
2364     Err.Clear
2365     If ZipPowerShell(folder, errorFile) Then
2366         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
2367         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
2368         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
2369         MakeZip = True: Exit Function
    End If
2371     Err.Clear
2372     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
2373     RecordMitigation "zip-shell-application", True, True
2374     If ZipWithShell(folder) Then
2375         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
2376         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
2377         MakeZip = True
    Else
2379         Err.Clear
2380         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
2382     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
2387     needle = """status"":" & Quote(status) & ",""error"""
2388     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
2394     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
2395     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
2400     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
2402     TryTopologySelect = topology.Select4(appendSelection, data)
2403     Exit Function
Failed:
2405     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
2410     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
2411     mitigations(itemName) = mitigations(itemName) + 1
2412     If primaryFailed Then
2413         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
2414         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
2415         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
2421     For Each itemName In mitigations.Keys
2422         If Len(entries) > 0 Then entries = entries & " "
2423         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
2424         If primaryFailures.Exists(itemName) Then
2425             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2428     If Len(entries) = 0 Then entries = "none"
2429     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
2434     For Each itemName In mitigations.Keys
2435         If Len(entries) > 0 Then entries = entries & ","
2436         counts = "{""count"":" & CStr(mitigations(itemName))
2437         If primaryFailures.Exists(itemName) Then
2438             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
2440         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
2442     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
2447     Set fs = CreateObject("Scripting.FileSystemObject")
2448     If Len(tried) > 0 Then tried = tried & "; "
2449     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
2451     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
2458     Set fs = CreateObject("Scripting.FileSystemObject")
2459     Select Case kind
        Case "part"
2461             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
2463             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
2465             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
2467     If Len(override) > 0 Then
2468         candidate = TryTemplate(override, tried)
2469         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2472     defaultTemplate = app.GetUserPreferenceStringValue(preference)
2473     If Len(defaultTemplate) > 0 Then
2474         candidate = TryTemplate(defaultTemplate, tried)
2475         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2478     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
2480     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2482     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2484     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2486     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2488     extension = fs.GetExtensionName(filename)
2489     For Each folder In Split(folders, ";")
2490         folder = Trim$(CStr(folder))
2491         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2493             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
2494             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2496             match = fs.BuildPath(folder, "*." & extension)
2497             If Len(tried) > 0 Then tried = tried & "; "
2498             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
2500             If fs.FolderExists(folder) Then
2501                 match = Dir$(match)
2502                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2504                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
2505                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
2506                     match = Dir$()
                Loop
            End If
        End If
    Next folder
2511     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
2515     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
2521     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
2522     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
2523     ExportGuard path
2524     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
2529     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
2531     ext = LCase$(fs.GetExtensionName(path))
2532     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
2534     If Not fs.FileExists(path) Then Exit Sub
2535     On Error Resume Next
2536     If ext = "dxf" Then
2537         text = SweepRead(path)
2538         If Err.Number = 0 Then
2539             cleaned = PrivacyScrub(text)
2540             If cleaned <> text Then SweepWrite path, cleaned
        End If
    Else
2543         problem = PdfGuard(path)
    End If
2545     If Err.Number <> 0 Then
2546         problem = "could not be checked"
2547         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
2549     Err.Clear
2550     On Error GoTo 0
2551     If Len(problem) > 0 Then
2552         If ext = "pdf" Then
2553             privateKept = True
2554             pdfPrivateReason = problem
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
2556             NameHold fs.GetFileName(path), problem
2557             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & problem & "; held for the final privacy decision"
2558             Exit Sub
        End If
2560         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
2561         stepLabel = currentIdentity & ": pdf privacy check"
2562         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Sub NameHold(ByVal leaf As String, ByVal reason As String, Optional ByVal rawNames As String = "")
2567     If nameHolds Is Nothing Then Set nameHolds = CreateObject("Scripting.Dictionary")
2568     If nameHolds.Exists(leaf) Then
2569         If InStr(CStr(nameHolds(leaf)), reason) = 0 Then nameHolds(leaf) = CStr(nameHolds(leaf)) & "; " & reason
    Else
2571         nameHolds(leaf) = reason
    End If
2573     If nameFound Is Nothing Then Set nameFound = CreateObject("Scripting.Dictionary")
2574     If Len(rawNames) = 0 Then rawNames = NameValues(reason)
2575     If nameFound.Exists(leaf) Then
2576         If Len(rawNames) > 0 And InStr(CStr(nameFound(leaf)), rawNames) = 0 Then nameFound(leaf) = CStr(nameFound(leaf)) & IIf(Len(CStr(nameFound(leaf))) > 0, ", ", "") & rawNames
    Else
2578         nameFound(leaf) = rawNames
    End If
End Sub

Private Function PersonalNameList(ByVal path As String) As String
    Dim regex As Object, item As Object, words As Variant, word As Variant, result As String, data As String
2584     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PersonalNameList Global"
2586     regex.Global = True
    stepLabel = currentIdentity & ": PersonalNameList IgnoreCase"
2588     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PersonalNameList Pattern"
2590     regex.Pattern = "(^|[\\/])Users[\\/]([^\\/]+)"
    stepLabel = currentIdentity & ": PersonalNameList Execute"
2592     For Each item In regex.Execute(path)
    stepLabel = currentIdentity & ": PersonalNameList SubMatches"
2594         word = CStr(item.SubMatches(1))
2595         If InStr("|public|default|all users|shared|", "|" & LCase$(CStr(word)) & "|") = 0 Then result = CStr(word)
    Next item
2597     data = AsciiLower(BytesAsLatin1(path, "utf-8"))
2598     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2599     For Each word In words
2600         If Len(CStr(word)) > 0 Then
2601             If NeedleInBytes(data, AsciiLower(BytesAsLatin1(CStr(word), "utf-8")), False, NameInsideComponents(LCase$(CStr(word)))) Then
2602                 If InStr(1, result, CStr(word), vbTextCompare) = 0 Then result = result & IIf(Len(result) > 0, ", ", "") & CStr(word)
            End If
        End If
    Next word
2606     PersonalNameList = result
End Function

Private Function NameValues(ByVal reason As String) As String
    Dim words As Variant, kinds As Variant, k As Long, result As String, seen As Object
2611     Set seen = CreateObject("Scripting.Dictionary")
2612     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2613     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2614     For k = 0 To 4
2615         If Len(CStr(words(k))) > 0 And InStr(reason, CStr(kinds(k))) > 0 Then
2616             If Not seen.Exists(CStr(words(k))) Then
2617                 seen.Add CStr(words(k)), True
2618                 If Len(result) > 0 Then result = result & ", "
2619                 result = result & CStr(words(k))
            End If
        End If
    Next k
2623     NameValues = result
End Function

Private Function PlainPlace(ByVal reason As String) As String
    Dim note As Variant, parts As Variant, where As String, kinds As String, place As String
    Dim labels As String, joined As String, values As Variant, k As Long, result As String, seen As Object
2629     Set seen = CreateObject("Scripting.Dictionary")
2630     For Each note In Split(reason, "; ")
2631         parts = Split(CStr(note), " held ", 2)
2632         where = parts(0): kinds = ""
2633         If UBound(parts) > 0 Then kinds = " / " & parts(1) & " / "
2634         Select Case where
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
2645         labels = ""
2646         If InStr(kinds, " / user name / ") > 0 Then labels = labels & "|your name"
2647         If InStr(kinds, " / profile folder / ") > 0 Then labels = labels & "|your profile folder name"
2648         If InStr(kinds, " / computer name / ") > 0 Then labels = labels & "|computer name"
2649         If InStr(kinds, " / domain / ") > 0 Then labels = labels & "|domain name"
2650         If InStr(kinds, " / logon server / ") > 0 Then labels = labels & "|logon server name"
2651         joined = ""
2652         If Len(labels) > 0 Then
2653             values = Split(Mid$(labels, 2), "|")
2654             For k = 0 To UBound(values)
2655                 If k > 0 Then
2656                     If k = UBound(values) Then
2657                         joined = joined & " and "
                    Else
2659                         joined = joined & ", "
                    End If
                End If
2662                 joined = joined & values(k)
            Next k
        End If
2665         If Len(joined) > 0 And joined <> "your name" Then place = place & ": " & joined
    stepLabel = currentIdentity & ": PlainPlace Exists"
2667         If Not seen.Exists(place) Then
    stepLabel = currentIdentity & ": PlainPlace Add"
2669             seen.Add place, True
2670             If Len(result) > 0 Then result = result & "; "
2671             result = result & place
        End If
    Next note
2674     PlainPlace = result
End Function

Private Sub NameFinish(ByVal folder As String)
    Dim tail As String, rowPos As Long, mitigationPos As Long, activeCount As Long, rowAllowed As Boolean
    Dim fs As Object, key As Variant, listing As String, count As Long, answer As Long, regex As Object, rows As Object, row As Object, leafRx As Object, leaf As Object, held As Boolean, prefix As String, updated As String, target As String, reason As String, destination As String, number As Long, moves As Object, movedKey As Variant
2680     Set fs = CreateObject("Scripting.FileSystemObject")
2681     namesAllowed = False
2682     If nameHolds Is Nothing Then Exit Sub
2683     For Each key In nameHolds.Keys
2684         If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then
2685             activeCount = activeCount + 1
2686             If Len(CStr(nameFound(key))) > 0 Then
2687                 count = count + 1
2688                 If count <= 15 Then listing = listing & CStr(key) & ": " & CStr(nameFound(key)) & " (" & PlainPlace(CStr(nameHolds(key))) & ")" & vbCrLf
            End If
        End If
    Next key
2692     If activeCount = 0 Then Exit Sub
2693     If count > 15 Then listing = listing & "+" & CStr(count - 15) & " more" & vbCrLf
    ' This one window deliberately displays names. No name list goes through a log or result writer.
2695     If count > 0 And Not IsUnattended() Then answer = CreateObject("WScript.Shell").Popup("These files still contain your name as SolidWorks wrote it:" & vbCrLf & listing & vbCrLf & "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload." & vbCrLf & "Cancel: keep them out of the zip, in the -private folder next to it (not deleted).", 120, "SolidWorks fixtures", vbOKCancel + vbDefaultButton2 + vbInformation)
2696     If answer = -1 Then AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: no answer in 120 s, kept private"
2697     namesAllowed = (answer = vbOK)
2698     listing = ""
2699     For Each key In nameHolds.Keys
2700         If fs.FileExists(fs.BuildPath(folder, CStr(key))) And Len(CStr(nameFound(key))) > 0 Then listing = listing & IIf(Len(listing) > 0, ", ", "") & CStr(key)
    Next key
2702     If count > 0 Then
2703         If namesAllowed Then
2704             AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: allowed for " & CStr(count) & " file(s); " & listing
        Else
2706             AppendLog folder, "setup", "name opt-in", 0, 0, "not allowed, " & CStr(count) & " file(s) kept private; " & listing
        End If
    End If
2709     Set regex = CreateObject("VBScript.RegExp")
2710     regex.Global = True
2711     regex.Pattern = "\{""id"":""([^""]+)"",""status"":""ok"",""error"":""[^""]*"",""files"":\[[^\]]*\]"
2712     Set rows = regex.Execute(resultRows)
2713     Set leafRx = CreateObject("VBScript.RegExp")
2714     leafRx.Global = True
2715     leafRx.Pattern = """([^""]+)"""
2716     For Each row In rows
2717         prefix = row.Value
2718         listing = Mid$(prefix, InStr(prefix, """files"":") + 8)
2719         held = False
2720         rowAllowed = namesAllowed
2721         reason = ""
2722         For Each leaf In leafRx.Execute(listing)
2723             key = CStr(leaf.SubMatches(0))
2724             If nameHolds.Exists(key) Then
2725                 held = True
2726                 If InStr(reason, CStr(nameHolds(key))) = 0 Then reason = reason & IIf(Len(reason) > 0, "; ", "") & CStr(nameHolds(key))
2727                 If Len(CStr(nameFound(key))) = 0 Then rowAllowed = False
            End If
        Next leaf
2730         If held Then
2731             If rowAllowed Then
2732                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept as written: the volunteer allowed their name (pdf " & reason & ")"
2733                 RecordMitigation "name-allowed", False, True
2734                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "mitigations: name-allowed=1"
2735                 rowPos = InStr(resultRows, prefix)
2736                 mitigationPos = InStr(rowPos + Len(prefix), resultRows, """mitigations"":{") + Len("""mitigations"":{")
2737                 If mitigationPos > Len("""mitigations"":{") Then
2738                     tail = Mid$(resultRows, mitigationPos)
2739                     resultRows = Left$(resultRows, mitigationPos - 1) & """name-allowed"":{""count"":1}" & IIf(Left$(tail, 1) = "}", "", ",") & tail
                End If
            Else
2742                 On Error GoTo MoveFailed
2743                 Set moves = Nothing
2744                 target = folder & "-private"
2745                 If Not fs.FolderExists(target) Then fs.CreateFolder target
2746                 Set moves = CreateObject("Scripting.Dictionary")
2747                 updated = prefix
2748                 For Each leaf In leafRx.Execute(listing)
2749                     key = CStr(leaf.SubMatches(0))
2750                     destination = fs.BuildPath(target, CStr(key))
2751                     number = 2
2752                     Do While fs.FileExists(destination)
2753                         destination = fs.BuildPath(target, fs.GetBaseName(CStr(key)) & " (" & CStr(number) & ")." & fs.GetExtensionName(CStr(key)))
2754                         number = number + 1
                    Loop
2756                     fs.MoveFile fs.BuildPath(folder, CStr(key)), destination
2757                     moves.Add CStr(key), destination
2758                     updated = Replace(updated, Quote(CStr(key)), Quote(fs.GetFileName(destination) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"))
                Next leaf
2760                 updated = Replace(updated, "{""id"":", "{""private"":true,""id"":")
2761                 resultRows = Replace(resultRows, prefix, updated)
2762                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept private: the pdf " & reason & "; moved to " & fs.GetFileName(target) & "; not in the zip and not published"
2763                 NamePrivateCount CStr(row.SubMatches(0))
            End If
        End If
NameNextRow:
2767         On Error GoTo 0
    Next row
2769     For Each key In nameHolds.Keys
2770         If Not namesAllowed Or Len(CStr(nameFound(key))) = 0 Then
2771             If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & CStr(key)
        End If
    Next key
2774     resultRows = Replace(resultRows, """name_opt_in"":false", """name_opt_in"":" & IIf(namesAllowed, "true", "false"))
2775     WriteUtf8 fs.BuildPath(folder, "results.json"), "[" & resultRows & "]"
2776     Exit Sub
MoveFailed:
2778     reason = Err.Description
2779     On Error Resume Next
2780     If Not moves Is Nothing Then
2781         For Each movedKey In moves.Keys
2782             fs.MoveFile CStr(moves(movedKey)), fs.BuildPath(folder, CStr(movedKey))
        Next movedKey
    End If
2785     On Error GoTo 0
2786     updated = Left$(prefix, InStr(prefix, Quote("files") & ":") + Len(Quote("files") & ":") - 1) & listing
2787     updated = Replace(updated, Quote("status") & ":" & Quote("ok"), Quote("status") & ":" & Quote("failed"))
2788     updated = Replace(updated, Quote("error") & ":" & Quote(""), Quote("error") & ":" & Quote("kept in place, not zipped: could not move to the -private folder (" & reason & ")"))
2789     resultRows = Replace(resultRows, prefix, updated)
2790     tail = NameCleanupFailed(fs, folder, listing, leafRx)
2791     If Len(tail) = 0 Then tail = "private move failed"
2792     If Len(tail) > 0 Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & tail
2793     Err.Clear
2794     Resume NameNextRow
End Sub

Private Function NameCleanupFailed(ByVal fs As Object, ByVal folder As String, ByVal listing As String, ByVal leafRx As Object) As String
    Dim leaf As Object, key As String, failed As String
2799     On Error Resume Next
2800     For Each leaf In leafRx.Execute(listing)
2801         key = CStr(leaf.SubMatches(0))
2802         If fs.FileExists(fs.BuildPath(folder, key)) Then failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2803         If Err.Number <> 0 Then
2804             failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2805             Err.Clear
        End If
    Next leaf
2808     NameCleanupFailed = failed
End Function

Private Function PdfBigEndianHit(ByVal data As String, ByVal word As String, ByVal wholeWord As Boolean) As Boolean
    ' Swap only the short needle, not millions of file bytes; the zero byte belongs to the preceding BE character.
    Dim little As String, needle As String, i As Long, pos As Long, before As String, after As String
2814     little = BytesAsLatin1(word, "unicode")
2815     For i = 1 To Len(little) - 1 Step 2
2816         needle = needle & Mid$(little, i + 1, 1) & Mid$(little, i, 1)
    Next i
2818     needle = AsciiLower(needle)
2819     If Len(needle) = 0 Then Exit Function
2820     pos = InStr(1, data, needle, vbBinaryCompare)
2821     Do While pos > 0
2822         before = ""
2823         after = ""
2824         If pos > 2 Then
2825             If Mid$(data, pos - 2, 1) = ChrW(0) Then before = Mid$(data, pos - 1, 1)
        End If
2827         If pos + Len(needle) < Len(data) Then
2828             If Mid$(data, pos + Len(needle), 1) = ChrW(0) Then after = Mid$(data, pos + Len(needle) + 1, 1)
        End If
2830         If wholeWord Then
2831             If Not IsAsciiAlnum(before) And Not IsAsciiAlnum(after) Then PdfBigEndianHit = True: Exit Function
        Else
2833             If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then PdfBigEndianHit = True: Exit Function
        End If
2835         pos = InStr(pos + 1, data, needle, vbBinaryCompare)
    Loop
End Function

Private Function PdfKind(ByVal data As String) As String
    Dim words As Variant, kinds As Variant, k As Long, word As String, f As Variant, scan As String
2841     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2842     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2843     scan = AsciiLower(data)
2844     For k = 0 To 4
2845         word = CStr(words(k))
2846         If Len(word) > 0 Then
2847             For Each f In Array(word, LCase$(word), UCase$(word))
2848                 If NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "utf-8")), False, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "unicode")), True, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(AnsiAsLatin1(CStr(f))), False, NameInsideComponents(LCase$(word))) Or PdfBigEndianHit(scan, CStr(f), NameInsideComponents(LCase$(word))) Then
2849                     If InStr(PdfKind, CStr(kinds(k))) = 0 Then PdfKind = PdfKind & IIf(Len(PdfKind) > 0, " / ", "") & CStr(kinds(k))
2850                     Exit For
                End If
            Next f
        End If
    Next k
End Function

Private Function PdfXmpDecoded(ByVal value As String, ByRef invalid As Boolean) As String
    Dim i As Long, finish As Long, token As String, digits As String, result As String, ch As String
    Dim code As Double, radix As Long, digit As Long, k As Long, wide As String
2860     invalid = False
2861     i = 1
2862     Do While i <= Len(value)
2863         ch = Mid$(value, i, 1)
2864         If ch = "&" Then
2865             finish = InStr(i + 1, value, ";")
2866             If finish = 0 Then GoTo InvalidReference
2867             token = Mid$(value, i + 1, finish - i - 1)
2868             Select Case token
                Case "amp": ch = "&"
                Case "lt": ch = "<"
                Case "gt": ch = ">"
                Case "quot": ch = ChrW(34)
                Case "apos": ch = "'"
                Case Else
2875                     radix = 10
2876                     If Left$(token, 1) <> "#" Then GoTo InvalidReference
2877                     digits = Mid$(token, 2)
2878                     If Left$(digits, 1) = "x" Then radix = 16: digits = Mid$(digits, 2)
2879                     If Len(digits) = 0 Then GoTo InvalidReference
2880                     code = 0
2881                     For k = 1 To Len(digits)
2882                         digit = InStr(1, "0123456789abcdef", LCase$(Mid$(digits, k, 1)), vbBinaryCompare) - 1
2883                         If digit < 0 Or digit >= radix Then GoTo InvalidReference
2884                         code = code * radix + digit
2885                         If code > 1114111 Then GoTo InvalidReference
                    Next k
2887                     If Not (code = 9 Or code = 10 Or code = 13 Or (code >= 32 And code <= 55295) Or (code >= 57344 And code <= 65533) Or code >= 65536) Then GoTo InvalidReference
2888                     If code < 65536 Then
2889                         wide = ChrW(IIf(code > 32767, code - 65536, code))
                    Else
2891                         code = code - 65536
2892                         wide = ChrW(55296 + Int(code / 1024) - 65536) & ChrW(56320 + (CLng(code) Mod 1024) - 65536)
                    End If
2894                     ch = BytesAsLatin1(wide, "utf-8")
            End Select
2896             i = finish
        End If
2898         result = result & ch
2899         i = i + 1
    Loop
2901     PdfXmpDecoded = result
2902     Exit Function
InvalidReference:
2904     invalid = True
End Function

Private Function PdfDecoded(ByVal value As String) As String
    Dim i As Long, c As String, result As String, digits As String, code As Long, k As Long
2909     i = 2
2910     Do While i < Len(value)
2911         c = Mid$(value, i, 1)
2912         If Left$(value, 1) = "<" Then
2913             If InStr("0123456789abcdefABCDEF", c) > 0 Then digits = digits & c
        ElseIf c = "\" Then
2915             i = i + 1
2916             c = Mid$(value, i, 1)
2917             If c >= "0" And c <= "7" Then
2918                 code = 0
2919                 k = 0
2920                 Do While i < Len(value) And k < 3
2921                     c = Mid$(value, i, 1)
2922                     If c < "0" Or c > "7" Then Exit Do
2923                     code = code * 8 + CLng(c)
2924                     i = i + 1
2925                     k = k + 1
                Loop
2927                 result = result & ChrW(code And 255)
2928                 i = i - 1
            Else
2930                 If c = vbCr Or c = vbLf Then
2931                     If c = vbCr And Mid$(value, i + 1, 1) = vbLf Then i = i + 1
                Else
2933                     If c = "n" Then c = vbLf
2934                     If c = "r" Then c = vbCr
2935                     If c = "t" Then c = vbTab
2936                     If c = "b" Then c = ChrW(8)
2937                     If c = "f" Then c = ChrW(12)
2938                     result = result & c
                End If
            End If
        Else
2942             result = result & c
        End If
2944         i = i + 1
    Loop
2946     If Left$(value, 1) = "<" Then
2947         If Len(digits) Mod 2 = 1 Then digits = digits & "0"
2948         For i = 1 To Len(digits) Step 2
2949             result = result & ChrW(CLng("&H" & Mid$(digits, i, 2)))
        Next i
    End If
2952     If Left$(result, 2) = ChrW(254) & ChrW(255) Then
2953         digits = ""
2954         For i = 3 To Len(result) - 1 Step 2
2955             digits = digits & Mid$(result, i + 1, 1) & Mid$(result, i, 1)
        Next i
2957         result = digits
    End If
2959     PdfDecoded = result
End Function

Private Function PdfInStream(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, finish As Long
2964     start = InStrRev(Left$(data, pos), "stream" & vbLf)
2965     If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
2966     Do While start > 1
2967         If Not IsAsciiAlnum(Mid$(data, start - 1, 1)) Then Exit Do
2968         finish = start - 1
2969         start = InStrRev(Left$(data, finish), "stream" & vbLf)
2970         If start = 0 Then start = InStrRev(Left$(data, finish), "stream" & vbCr)
    Loop
2972     If start > 0 Then
2973         finish = InStr(start, data, "endstream")
2974         PdfInStream = (finish = 0 Or pos < finish)
    End If
End Function

Private Function PdfNameDecoded(ByVal itemName As String) As String
    ' Decodes #xx escapes in a PDF name; the invalid-hex form keeps its # so it never matches a known key.
    Dim i As Long, result As String, code As String
2981     i = 1
2982     Do While i <= Len(itemName)
2983         code = Mid$(itemName, i + 1, 2)
2984         If Mid$(itemName, i, 1) = "#" And code Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
2985             result = result & ChrW(CLng("&H" & code))
2986             i = i + 3
        Else
2988             result = result & Mid$(itemName, i, 1)
2989             i = i + 1
        End If
    Loop
2992     PdfNameDecoded = result
End Function

Private Function PdfLiteralEnd(ByVal data As String, ByVal start As Long, ByVal limit As Long) As Long
    ' 1-based position of the ")" that closes the literal string opened at start (nested parentheses counted, backslash escapes skipped); 0 when it never closes.
    Dim depth As Long, i As Long, c As String
2998     i = start
2999     Do While i <= limit
3000         c = Mid$(data, i, 1)
3001         If c = "\" Then
3002             i = i + 1
        ElseIf c = "(" Then
3004             depth = depth + 1
        ElseIf c = ")" Then
3006             depth = depth - 1
3007             If depth = 0 Then PdfLiteralEnd = i: Exit Function
        End If
3009         i = i + 1
    Loop
End Function

Private Function PdfPlainMetadata(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, head As String, regex As Object, depth As Long, i As Long, pair As String
3015     If Not PdfInStream(data, pos) Then Exit Function
3016     start = InStrRev(Left$(data, pos), "stream")
3017     head = RTrim$(Left$(data, start - 1))
3018     If Right$(head, 2) <> ">>" Then Exit Function
3019     depth = 1
3020     i = Len(head) - 2
3021     Do While i > 1 And depth > 0
3022         pair = Mid$(head, i - 1, 2)
3023         If pair = ">>" Then depth = depth + 1: i = i - 1
3024         If pair = "<<" Then depth = depth - 1: i = i - 1
3025         If depth > 0 Then i = i - 1
    Loop
3027     If depth <> 0 Then Exit Function
3028     head = PdfNameDecoded(Mid$(head, i))
3029     Set regex = CreateObject("VBScript.RegExp")
3030     regex.Pattern = "/Type\s*/Metadata\b"
3031     If Not regex.Test(head) Then Exit Function
3032     regex.Pattern = "/Filter\b"
3033     If regex.Test(head) Then Exit Function
3034     PdfPlainMetadata = True
End Function

Private Function PdfPlan(ByVal data As String, ByRef cleaned As String, ByRef unsafe As Boolean) As String
    Dim outside As String, fieldStack As Collection, allowed As Boolean, invalidReference As Boolean, decodedKind As String
    Dim streamSpans As Object, streamAt As Long, skipTo As Long, literalEnd As Long, literalLimit As Long, inRaw As Boolean, keyName As String
    Dim regex As Object, found As Object, item As Object, value As String, kind As String, where As String, notes As String, pos As Long, replacement As String, field As String, node As Object, nodes As Object, packet As Object, packets As Object
3041     cleaned = data
3042     unsafe = False
3043     Set regex = CreateObject("VBScript.RegExp")
3044     regex.Global = True
3045     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
3046     Set streamSpans = regex.Execute(data)
3047     regex.Pattern = "(/([A-Za-z0-9#]+)\s*)?(\(|<([0-9a-fA-F\s]*)>)"
3048     Set found = regex.Execute(data)
3049     skipTo = 0
3050     For Each item In found
3051         If item.FirstIndex < skipTo Then GoTo StringDone
3052         value = CStr(item.SubMatches(2))
3053         pos = item.FirstIndex + Len(item.Value) - Len(value) + 1
3054         If value = "(" Then
            ' A real scanner: nested parentheses and backslash escapes. Inside a raw stream it stops at the stream's end.
3056             literalLimit = Len(data)
3057             inRaw = False
3058             Do While streamAt < streamSpans.Count
3059                 If streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length >= pos Then Exit Do
3060                 streamAt = streamAt + 1
            Loop
3062             If streamAt < streamSpans.Count Then
3063                 If streamSpans.Item(streamAt).FirstIndex < pos Then inRaw = True: literalLimit = streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length
            End If
3065             literalEnd = PdfLiteralEnd(data, pos, literalLimit)
3066             If literalEnd = 0 Then
3067                 If inRaw Then
3068                     skipTo = literalLimit
3069                     GoTo StringDone
                End If
3071                 If Len(notes) > 0 Then notes = notes & "; "
3072                 kind = PdfKind(data)
3073                 If Len(kind) = 0 Then kind = "an unknown name kind"
3074                 notes = notes & "elsewhere held " & kind
3075                 unsafe = True
3076                 Exit For
            End If
3078             value = Mid$(data, pos, literalEnd - pos + 1)
3079             skipTo = literalEnd
        End If
3081         kind = PdfKind(PdfDecoded(value))
3082         If Len(kind) > 0 Then
3083             keyName = PdfNameDecoded(CStr(item.SubMatches(1)))
3084             where = "/" & keyName
3085             If InStr("|Author|Title|Creator|Producer|Subject|Keywords|", "|" & keyName & "|") = 0 Or Len(keyName) = 0 Then where = "elsewhere": unsafe = True
3086             If InStrRev(Left$(data, item.FirstIndex), "<<") <= InStrRev(Left$(data, item.FirstIndex), ">>") Then where = "elsewhere": unsafe = True
3087             If PdfInStream(data, pos) Then where = "inside a content stream": unsafe = True
3088             If Len(notes) > 0 Then notes = notes & "; "
3089             notes = notes & where & " held " & kind
3090             If where <> "inside a content stream" And where <> "elsewhere" Then
3091                 replacement = "(" & String$(Len(value) - 2, "x") & ")"
3092                 If Left$(value, 1) = "<" Then replacement = "<" & String$(Len(value) - 2, "0") & ">"
3093                 Mid$(cleaned, pos, Len(value)) = replacement
            End If
        End If
StringDone:
    Next item
3098     regex.Pattern = "<(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)\b[\s\S]*?</(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)>"
3099     Set packets = regex.Execute(data)
3100     For Each packet In packets
3101         regex.Pattern = "<[^>]*>|[^<]+"
3102         Set nodes = regex.Execute(packet.Value)
3103         field = "elsewhere"
3104         Set fieldStack = New Collection
3105         For Each node In nodes
3106             value = node.Value
3107             decodedKind = PdfKind(PdfXmpDecoded(value, invalidReference))
3108             If invalidReference Then
3109                 If Len(notes) > 0 Then notes = notes & "; "
3110                 notes = notes & "elsewhere held an unknown name kind"
3111                 unsafe = True
            End If
3113             If Left$(value, 1) = "<" Then
3114                 If Len(decodedKind) > 0 Then
3115                     If Len(notes) > 0 Then notes = notes & "; "
3116                     notes = notes & "elsewhere held " & decodedKind
3117                     unsafe = True
                End If
3119                 If Left$(value, 2) = "</" Then
3120                     field = "elsewhere"
3121                     If fieldStack.Count > 0 Then
3122                         field = CStr(fieldStack(fieldStack.Count))
3123                         fieldStack.Remove fieldStack.Count
                    End If
                ElseIf Left$(value, 2) <> "<?" And Left$(value, 2) <> "<!" And Right$(value, 2) <> "/>" Then
3126                     fieldStack.Add field
3127                     allowed = False
3128                     For Each item In Array("dc:creator", "xmp:CreatorTool", "pdf:Producer", "dc:title", "dc:description", "pdf:Keywords")
3129                         regex.Pattern = "^<" & CStr(item) & "(\s|>|/)"
3130                         If regex.Test(value) Then field = CStr(item): allowed = True
                    Next item
3132                     If Not allowed Then
3133                         regex.Pattern = "^<rdf:(Seq|Bag|Alt|li)\b"
3134                         If Not regex.Test(value) Then field = "elsewhere"
                    End If
                End If
            Else
3138                 kind = decodedKind
3139                 If Len(kind) > 0 Then
3140                     pos = packet.FirstIndex + node.FirstIndex + 1
3141                     where = field
3142                     If PdfInStream(data, pos) And Not PdfPlainMetadata(data, pos) Then where = "inside a content stream"
3143                     If Len(notes) > 0 Then notes = notes & "; "
3144                     notes = notes & where & " held " & kind
3145                     If where = "elsewhere" Or where = "inside a content stream" Then
3146                         unsafe = True
                    Else
3148                         Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")
                    End If
                End If
            End If
        Next node
    Next packet
3154     outside = cleaned
3155     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
3156     For Each item In regex.Execute(cleaned)
3157         kind = PdfKind(item.Value)
3158         If Len(kind) > 0 Then
3159             If Len(notes) > 0 Then notes = notes & "; "
3160             notes = notes & "inside a content stream held " & kind
3161             If PdfPlainMetadata(data, item.FirstIndex + 8) Then
3162                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream /Type /Metadata no filter held " & kind & "; decode helper " & scanHelperStatus
            Else
3164                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held " & kind & "; decode helper " & scanHelperStatus
            End If
3166             unsafe = True
        End If
3168         Mid$(outside, item.FirstIndex + 1, Len(item.Value)) = String$(Len(item.Value), ChrW(0))
    Next item
3170     kind = PdfKind(outside)
3171     If Len(kind) > 0 Then
3172         If Len(notes) > 0 Then notes = notes & "; "
3173         notes = notes & "elsewhere held " & kind
3174         unsafe = True
    End If
3176     PdfPlan = notes
End Function

Private Sub PdfWrite(ByVal path As String, ByVal data As String)
    Dim stream As Object
3181     Set stream = CreateObject("ADODB.Stream")
3182     stream.Type = 2
3183     stream.Charset = "iso-8859-1"
3184     stream.Open
3185     stream.WriteText data
3186     stream.SaveToFile path, 2
3187     stream.Close
End Sub

Private Function PdfStreams(ByVal path As String, ByVal data As String) As String
    Dim fs As Object, tempDir As String, scanFile As String, scriptPath As String, script As String, command As String
    Dim code As Long, decoded As String, cleaned As String, notes As String, kind As String, unsafe As Boolean, where As String, label As Variant, scanPass As Long, scanPath As String
    Dim failureNumber As Long, failureText As String
3194     On Error GoTo Failed
3195     Set fs = CreateObject("Scripting.FileSystemObject")
3196     tempDir = fs.BuildPath(fs.GetSpecialFolder(2), "FixtureScan-" & fs.GetTempName)
3197     If Len(currentFolder) > 0 Then
3198         If LCase$(Left$(fs.GetAbsolutePathName(tempDir), Len(fs.GetAbsolutePathName(currentFolder)) + 1)) = LCase$(fs.GetAbsolutePathName(currentFolder) & "\") Then Err.Raise 5, , "scan temp must be outside the output folder"
    End If
3200     fs.CreateFolder tempDir
3201     scanTempDir = tempDir
3202     scanFile = fs.BuildPath(tempDir, "FixtureScan-decoded.bin")
3203     scriptPath = fs.BuildPath(tempDir, "scan.ps1")
3204     script = script & "param([string]$pdf,[string]$output)" & vbCrLf
3205     script = script & "$ErrorActionPreference='Stop'" & vbCrLf
3206     script = script & "try {" & vbCrLf
3207     script = script & " $bytes=[IO.File]::ReadAllBytes($pdf); $enc=[Text.Encoding]::GetEncoding(28591); $text=$enc.GetString($bytes)" & vbCrLf
3208     script = script & " $sink=New-Object IO.MemoryStream; $metadataSink=New-Object IO.MemoryStream" & vbCrLf
3209     script = script & " foreach($m in [regex]::Matches($text,'\bstream(?:\r\n|\r|\n)')) {" & vbCrLf
3210     script = script & "  $prefix=$text.Substring(0,$m.Index).TrimEnd(); if(!$prefix.EndsWith('>>')) { throw 'dictionary' }" & vbCrLf
3211     script = script & "  $depth=1; $i=$prefix.Length-2" & vbCrLf
3212     script = script & "  while($i -gt 0 -and $depth -gt 0) { $i--; $pair=$prefix.Substring([Math]::Max(0,$i-1),2); if($pair -eq '>>'){$depth++;$i--} elseif($pair -eq '<<'){$depth--;$i--} }" & vbCrLf
3213     script = script & "  if($depth -ne 0){throw 'dictionary'}; $dict=$prefix.Substring($i)" & vbCrLf
3214     script = script & "  $dict=[regex]::Replace($dict,'/[^\x00\t\n\f\r ()<>\[\]{}/%]*',{param($m) [regex]::Replace($m.Value,'#([0-9A-Fa-f]{2})',{param($h) [string][char][Convert]::ToInt32($h.Groups[1].Value,16)})})" & vbCrLf
3215     script = script & "  if([regex]::IsMatch($dict,'/[^\x00\t\n\f\r ()<>\[\]{}/%]*#')){throw 'name'}" & vbCrLf
3216     script = script & "  $len=[regex]::Match($dict,'/Length\s+(\d+)\b(?!\s+\d+\s+R)'); if(!$len.Success){throw 'length'}" & vbCrLf
3217     script = script & "  $start=$m.Index+$m.Length; $size=[int]$len.Groups[1].Value; $end=$text.IndexOf('endstream',$start)" & vbCrLf
3218     script = script & "  if($end -lt ($start+$size)){throw 'length'}; if($text.Substring($start+$size,$end-$start-$size) -notmatch '^(\r\n|\r|\n)?$'){throw 'length'}" & vbCrLf
3219     script = script & "  if($dict -notmatch '/Filter\b'){continue}" & vbCrLf
3220     script = script & "  if($dict -notmatch '/Filter\s*/FlateDecode\b'){throw 'filter'}" & vbCrLf
3221     script = script & "  $pred=[regex]::Match($dict,'/Predictor\s+(\d+)'); if($pred.Success -and [int]$pred.Groups[1].Value -ge 2){throw 'predictor'}" & vbCrLf
3222     script = script & "  if($size -lt 8){throw 'inflate'}" & vbCrLf
3223     script = script & "  $cmf=[int]$bytes[$start]; $flg=[int]$bytes[$start+1]" & vbCrLf
3224     script = script & "  if(($cmf -band 15) -ne 8 -or ($cmf -shr 4) -gt 7 -or (($cmf*256+$flg)%31) -ne 0 -or ($flg -band 32) -ne 0){throw 'zlib'}" & vbCrLf
3225     script = script & "  $input=New-Object IO.MemoryStream(,$bytes[($start+2)..($start+$size-5)])" & vbCrLf
3226     script = script & "  $deflate=New-Object IO.Compression.DeflateStream($input,[IO.Compression.CompressionMode]::Decompress)" & vbCrLf
3227     script = script & "  $decoded=New-Object IO.MemoryStream; $buffer=New-Object byte[] 8192" & vbCrLf
3228     script = script & "  try { while(($n=$deflate.Read($buffer,0,$buffer.Length)) -gt 0){$decoded.Write($buffer,0,$n); if($decoded.Length -gt 4194304){throw 'size'}} } finally {$deflate.Dispose();$input.Dispose()}" & vbCrLf
3229     script = script & "  $raw=$decoded.ToArray(); $decoded.Dispose()" & vbCrLf
3230     script = script & "  [long]$a=1; [long]$b=0; foreach($v in $raw){$a=($a+$v)%65521;$b=($b+$a)%65521}" & vbCrLf
3231     script = script & "  [long]$check=($b*65536+$a); [long]$expected=0; for($j=$start+$size-4;$j -lt $start+$size;$j++){$expected=$expected*256+$bytes[$j]}" & vbCrLf
3232     script = script & "  if($check -ne $expected){throw 'checksum'}" & vbCrLf
3233     script = script & "  $destination=$sink; if($dict -match '/Type\s*/Metadata\b'){$destination=$metadataSink}; $destination.Write($raw,0,$raw.Length); $destination.WriteByte(10); if(($sink.Length+$metadataSink.Length) -gt 4194304){throw 'size'}" & vbCrLf
3234     script = script & " }" & vbCrLf
3235     script = script & " [IO.File]::WriteAllBytes($output,$sink.ToArray()); $sink.Dispose(); [IO.File]::WriteAllBytes($output+'.metadata',$metadataSink.ToArray()); $metadataSink.Dispose()" & vbCrLf
3236     script = script & " [IO.File]::WriteAllText($output+'.status','ok'); exit 0" & vbCrLf
3237     script = script & "} catch { [IO.File]::WriteAllText($output+'.status','held:unreadable'); exit 1 }" & vbCrLf
3238     WriteUtf8 scriptPath, script
    ' Outer PowerShell waits for the hidden helper, checks its exit code, and kills it after 60 s.
3240     command = "$p=Start-Process powershell.exe -WindowStyle Hidden -PassThru -ArgumentList '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File """ & Replace(scriptPath, "'", "''") & """ -pdf """ & Replace(path, "'", "''") & """ -output """ & Replace(scanFile, "'", "''") & """'; if(!$p.WaitForExit(60000)){$p.Kill();exit 124};exit $p.ExitCode"
3241     WriteUtf8 fs.BuildPath(tempDir, "launch.ps1"), command
3242     code = CreateObject("WScript.Shell").Run("powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File " & Chr$(34) & fs.BuildPath(tempDir, "launch.ps1") & Chr$(34), 0, True)
3243     If code = 124 Then
3244         scanHelperStatus = "timeout"
3245         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper timeout"
3246         GoTo Held
    End If
3248     If code <> 0 Then GoTo Held
3249     If Not fs.FileExists(scanFile & ".status") Then GoTo Held
3250     If Trim$(ReadLatin1(scanFile & ".status", 256)) <> "ok" Then GoTo Held
3251     scanHelperStatus = "ok"
3252     For scanPass = 0 To 1
3253         scanPath = scanFile
3254         where = "inside a content stream"
3255         If scanPass = 1 Then
3256             scanPath = scanFile & ".metadata"
3257             where = "in compressed metadata"
        End If
3259         decoded = ReadLatin1(scanPath, 4194304)
3260         notes = PdfPlan(decoded, cleaned, unsafe)
3261         kind = PdfKind(decoded)
3262         If Len(notes) > 0 Or Len(kind) > 0 Then
3263             If Len(kind) = 0 Then
3264                 For Each label In Array("user name", "profile folder", "computer name", "domain", "logon server")
3265                     If InStr(notes, CStr(label)) > 0 Then kind = kind & IIf(Len(kind) > 0, " / ", "") & CStr(label)
                Next label
3267                 If Len(kind) = 0 Then kind = PdfKind(data)
3268                 If Len(kind) = 0 Then kind = "an unknown name kind"
            End If
3270             If Len(PdfStreams) > 0 Then PdfStreams = PdfStreams & "; "
3271             If Len(notes) > 0 Then
3272                 For Each label In Split(notes, "; ")
3273                     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(label) & "; stream /FlateDecode; decode helper ok"
                Next label
3275                 PdfStreams = PdfStreams & notes
            Else
3277                 PdfStreams = PdfStreams & where & " held " & kind
3278                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & where & " held " & kind & "; stream /FlateDecode; decode helper ok"
            End If
        End If
    Next scanPass
ScanCleanup:
3283     On Error Resume Next
3284     Set fs = CreateObject("Scripting.FileSystemObject")
3285     If Len(tempDir) > 0 Then
3286         ScanTempRemove tempDir
    End If
3288     If Err.Number <> 0 Then
3289         PdfStreams = "a compressed part it could not read held an unknown name kind"
3290         Err.Clear
    Else
3292         scanTempDir = ""
    End If
3294     On Error GoTo 0
3295     If failureNumber <> 0 Then Err.Raise failureNumber, "PdfStreams", failureText
3296     Exit Function
Held:
3298     If scanHelperStatus <> "timeout" Then scanHelperStatus = "held:unreadable"
3299     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper " & scanHelperStatus
3300     PdfStreams = "a compressed part it could not read held an unknown name kind"
3301     GoTo ScanCleanup
Failed:
3303     failureNumber = Err.Number: failureText = Err.Description
3304     Resume ScanCleanup
End Function

Private Function PdfGuard(ByVal path As String) As String
    Dim data As String, cleaned As String, again As String, notes As String, remaining As String, unsafe As Boolean, hit As Variant
3309     stepLabel = currentIdentity & ": pdf privacy check"
3310     scanHelperStatus = "not run"
3311     On Error GoTo Failed
3312     data = ReadLatin1(path, 4194304)
3313     notes = PdfPlan(data, cleaned, unsafe)
3314     remaining = PdfStreams(path, data)
3315     If Len(remaining) > 0 Then
3316         If Len(notes) > 0 Then
3317             For Each hit In Split(notes, "; ")
3318                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
            Next hit
3320             remaining = notes & "; " & remaining
        End If
3322         PdfGuard = remaining
3323         Exit Function
    End If
3325     If Len(notes) = 0 Then Exit Function
3326     For Each hit In Split(notes, "; ")
3327         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
    Next hit
3329     If unsafe Then
3330         PdfGuard = notes
3331         Exit Function
    End If
3333     PdfWrite path, cleaned
3334     data = ReadLatin1(path, 4194304)
3335     If data <> cleaned Then PdfGuard = notes & "; write/read verification failed": Exit Function
3336     remaining = PdfStreams(path, data)
3337     If Len(remaining) > 0 Then PdfGuard = remaining: Exit Function
3338     remaining = PdfPlan(data, again, unsafe)
3339     If Len(remaining) > 0 Then PdfGuard = notes & "; re-check found a hit": Exit Function
3340     For Each hit In Split(notes, "; ")
3341         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; replaced in place, re-checked clean"
    Next hit
3343     RecordMitigation "pdf-metadata-scrubbed", False, True
3344     Exit Function
Failed:
3346     If Len(notes) = 0 Then notes = "elsewhere held an unknown name kind"
3347     Err.Clear
3348     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & notes & "; decode helper " & scanHelperStatus
3349     PdfGuard = notes & "; could not be checked or scrubbed"
End Function

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
3355     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
3357     value = CStr(doc.SummaryInfo(field))
3358     If Err.Number <> 0 Then
3359         Err.Clear
3360         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
3362         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
3364         result = NEUTRAL_VALUE
    Else
3366         result = "set by SolidWorks (redacted)"
    End If
3368     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
3373     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
3379     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
3384     For field = 2 To 5
3385         status = SummaryStatus(field)
3386         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
3392     labels = Array("author", "keywords", "comment", "savedby")
3393     For field = 2 To 5
3394         status = rbStatus(field)
3395         If Len(status) = 0 Then status = "not read"
3396         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
3398     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
3404     If launched Then
3405         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
3407         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
3409         note = "user name notice: shown, answer OK"
    End If
3411     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
3416     Set stream = CreateObject("ADODB.Stream")
3417     stream.Type = 2
3418     stream.Charset = charset
3419     stream.Open
3420     stream.LoadFromFile path
3421     text = stream.ReadText
3422     stream.Close
3423     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
3429     Set stream = CreateObject("ADODB.Stream")
3430     stream.Type = 2
3431     stream.Charset = "utf-8"
3432     stream.Open
3433     stream.WriteText text
3434     stream.Position = 0
3435     stream.Type = 1
3436     stream.Position = 3
3437     again = stream.Read
3438     stream.Close
3439     same = (UBound(again) = UBound(bytes))
3440     If same Then
3441         For i = 0 To UBound(bytes)
3442             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
3445     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
3453     Set stream = CreateObject("ADODB.Stream")
3454     stream.Type = 1
3455     stream.Open
3456     stream.LoadFromFile path
3457     size = stream.Size
3458     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
3459     If size = 0 Then
3460         stream.Close
3461         sweepEncoding = "utf-8"
3462         SweepRead = ""
3463         Exit Function
    End If
3465     bytes = stream.Read
3466     stream.Close
3467     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
3468         sweepEncoding = "utf-16-le-bom"
3469         SweepRead = SweepText(path, "unicode")
3470         Exit Function
    End If
3472     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
3473         sweepEncoding = "utf-16-be-bom"
3474         SweepRead = SweepText(path, "unicodeFFFE")
3475         Exit Function
    End If
3477     If size >= 3 Then
3478         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
3479             sweepEncoding = "utf-8-bom"
3480             SweepRead = SweepText(path, "utf-8")
3481             Exit Function
        End If
    End If
3484     For i = 0 To UBound(bytes)
3485         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
3487     text = SweepText(path, "utf-8")
3488     If SweepReencodes(text, bytes) Then
3489         sweepEncoding = "utf-8"
3490         SweepRead = text
3491         Exit Function
    End If
3493     sweepEncoding = "ansi"
3494     channel = FreeFile
3495     Open path For Binary Access Read As #channel
3496     text = Space$(LOF(channel))
3497     Get #channel, , text
3498     Close #channel
3499     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
3505     Select Case sweepEncoding
        Case "utf-8"
3507             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
3509             Set stream = CreateObject("ADODB.Stream")
3510             stream.Type = 2
3511             If sweepEncoding = "utf-16-le-bom" Then
3512                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
3514                 stream.Charset = "unicodeFFFE"
            Else
3516                 stream.Charset = "utf-8"
            End If
3518             stream.Open
3519             stream.WriteText text
3520             stream.SaveToFile path, 2
3521             stream.Close
        Case Else
3523             Set fs = CreateObject("Scripting.FileSystemObject")
3524             If fs.FileExists(path) Then fs.DeleteFile path, True
3525             channel = FreeFile
3526             Open path For Binary Access Write As #channel
3527             Put #channel, , text
3528             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
3535     Set stream = CreateObject("ADODB.Stream")
3536     stream.Type = 2
3537     stream.Charset = "iso-8859-1"
3538     stream.Open
3539     stream.LoadFromFile path
3540     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
3541     text = stream.ReadText
3542     stream.Close
3543     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
3549     Set stream = CreateObject("ADODB.Stream")
3550     stream.Type = 2
3551     stream.Charset = charset
3552     stream.Open
3553     stream.WriteText text
3554     stream.Position = 0
3555     stream.Type = 1
3556     If charset = "utf-8" Then skip = 3
3557     If charset = "unicode" Then skip = 2
3558     stream.Position = skip
3559     If stream.Size > skip Then
3560         bytes = stream.Read
3561         For i = 0 To UBound(bytes)
3562             result = result & ChrW(bytes(i))
        Next i
    End If
3565     stream.Close
3566     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
3572     ok = True
3573     For i = 1 To Len(text)
3574         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
3576     If ok Then
3577         For i = 1 To Len(text)
3578             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
3581     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
3587     For code = 65 To 90
3588         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
3590     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
3598     unit = 1
3599     If wide Then unit = 2
3600     If Len(needle) > 0 Then
3601         pos = InStr(1, data, needle, vbBinaryCompare)
3602         Do While pos > 0 And Not found
3603             before = ""
3604             after = ""
3605             If pos > unit Then before = Mid$(data, pos - unit, 1)
3606             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
3607             If word Then
3608                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
3610                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
3612             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
3615     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
3623     data = AsciiLower(ReadLatin1(path, 4194304))
3624     words(0) = EnvText("USERNAME")
3625     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
3626     words(2) = EnvText("COMPUTERNAME")
3627     words(3) = EnvText("USERDOMAIN")
3628     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
3629     For k = 0 To 4
3630         word = words(k)
3631         If Len(word) > 0 Then
3632             isWord = NameInsideComponents(LCase$(word))
3633             forms(0) = word
3634             forms(1) = LCase$(word)
3635             forms(2) = UCase$(word)
3636             For f = 0 To 2
3637                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
3638                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
3639                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
3640                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
3642                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
3647     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3652     For attempt = 1 To 3
3653         If Not done Then
3654             On Error Resume Next
3655             Err.Clear
3656             If fs.FileExists(path) Then fs.DeleteFile path, True
3657             done = (Err.Number = 0 And Not fs.FileExists(path))
3658             Err.Clear
3659             On Error GoTo 0
        End If
    Next attempt
3662     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3667     For attempt = 1 To 3
3668         If Not done Then
3669             On Error Resume Next
3670             Err.Clear
3671             fs.CreateTextFile(path, True).Close
3672             done = (Err.Number = 0)
3673             Err.Clear
3674             On Error GoTo 0
        End If
    Next attempt
3677     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
3681     If Len(notes) > 0 Then notes = notes & " | "
3682     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
3691     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
3692     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
3693     why = "stray file, name found"
3694     On Error Resume Next
3695     hit = StrayHasNeedle(path)
3696     If Err.Number <> 0 Then
3697         hit = True
3698         why = "stray file, unreadable"
3699         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
3701     Err.Clear
3702     On Error GoTo 0
3703     If Not hit Then Exit Sub
3704     If SweepDelete(fs, path) Then
3705         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
3707         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
3709         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3710         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
3718     fileName = fs.GetFileName(path)
3719     ext = LCase$(fs.GetExtensionName(path))
3720     If LCase$(Left$(fileName, 12)) = "fixturescan-" Then
3721         privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
3722         SweepNote notes, "zip refused: scan temp in output folder"
3723         Exit Sub
    End If
3725     If InStr(", " & privateStuck & ", ", ", " & fileName & ", ") > 0 Then Exit Sub
3726     If ext = "pdf" Then
3727         If Not nameHolds Is Nothing Then
3728             If nameHolds.Exists(fileName) Then
3729                 If Not namesAllowed Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
3730                 Exit Sub
            End If
        End If
    End If
3734     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
3735         If Not SweepDelete(fs, path) Then
3736             If SweepTruncate(fs, path) Then
3737                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
3739                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
3742         Exit Sub
    End If
3744     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
3745         SweepStray fs, path, fileName, ext, notes
3746         Exit Sub
    End If
3748     For attempt = 1 To 3
3749         If Not done Then
3750             On Error Resume Next
3751             Err.Clear
3752             text = SweepRead(path)
3753             If Err.Number = 0 Then
3754                 cleaned = PrivacyScrub(text)
3755                 If cleaned <> text Then SweepWrite path, cleaned
            End If
3757             done = (Err.Number = 0)
3758             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
3759             Err.Clear
3760             On Error GoTo 0
        End If
    Next attempt
3763     If done Then Exit Sub
3764     reason = "unreadable"
3765     If capped Then reason = "too large to check (over 4 MB)"
3766     sweepEmptiedCount = sweepEmptiedCount + 1
3767     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
3768     sweepEmptied = sweepEmptied & fileName
3769     If SweepTruncate(fs, path) Then
3770         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
3772         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
3774         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3775         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
3781     sweepListFailed = True
3782     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
3783     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
3788     On Error Resume Next
3789     Err.Clear
3790     Set here = fs.GetFolder(dirPath)
3791     If Err.Number = 0 Then Set children = here.Files
3792     If Err.Number = 0 Then
3793         For Each item In children
3794             list = list & item.Path & vbLf
        Next item
    End If
3797     If Err.Number <> 0 Then SweepListFailure dirPath, notes
3798     entries = Split(list, vbLf)
3799     For i = 0 To UBound(entries)
3800         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
3802     list = ""
3803     If Not here Is Nothing Then Set children = here.SubFolders
3804     If Err.Number = 0 And Not here Is Nothing Then
3805         For Each item In children
3806             list = list & item.Path & vbLf
        Next item
    End If
3809     If Err.Number <> 0 Then SweepListFailure dirPath, notes
3810     entries = Split(list, vbLf)
3811     For i = 0 To UBound(entries)
3812         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
3819     Set fs = CreateObject("Scripting.FileSystemObject")
3820     SweepFolder fs, folder, notes
3821     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
3822     If sweepAnsiSkipped Then
3823         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
3824         sweepAnsiSkipped = False
    End If
3826     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3834     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3836     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3838     doc.SummaryInfo(4) = ""
3839     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3841     doc.SummaryInfo(5) = NEUTRAL_VALUE
3842     Err.Clear
3843     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
3845     Set manager = doc.Extension.CustomPropertyManager("")
3846     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
3848         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
3850         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
3853     configs = doc.GetConfigurationNames()
3854     If Not IsEmpty(configs) Then
3855         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
3857             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
3858             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
3860                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
3862                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
3870     text = Replace(text, "\", "\\")
3871     text = Replace(text, Chr$(34), "\" & Chr$(34))
3872     text = Replace(text, vbCr, "\r")
3873     text = Replace(text, vbLf, "\n")
3874     text = Replace(text, vbTab, "\t")
3875     For code = 0 To 31
3876         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
3878     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
3883     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
3884     Set regex = CreateObject("VBScript.RegExp")
3885     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
3889     text = PrivacyScrub(text)
3890     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
3891     text = regex.Replace(text, "<path>")
3892     regex.Pattern = "\\\\[^\s""']+"
3893     text = regex.Replace(text, "<path>")
3894     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
3895     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
3900     Set stream = CreateObject("ADODB.Stream")
3901     stream.Type = 2
3902     stream.Charset = "utf-8"
3903     stream.Open
3904     stream.WriteText text
3905     stream.Position = 0
3906     stream.Type = 1
3907     stream.Position = 3
3908     Set binaryStream = CreateObject("ADODB.Stream")
3909     binaryStream.Type = 1
3910     binaryStream.Open
3911     stream.CopyTo binaryStream
3912     binaryStream.SaveToFile path, 2
3913     binaryStream.Close
3914     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
3920     If Not replayingPicks Then RememberPick entity, appendSelection, mark
3921     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
3923     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
3925     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
3928     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
3930     If TypeOf entity Is SldWorks.SketchSegment Then
3931         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
3933         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
3935         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
3939         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3940         selected = TryTopologySelect(topology, appendSelection, data)
3941         afterSelect = before
3942         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
3944             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
3945             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
3946             If Select4Grew(appendSelection, before, afterSelect) Then
3947                 RecordMitigation "select4-false-but-selected", True
3948                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
3949                 selected = True
            End If
        End If
3952         If Not selected Then
3953             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
3955             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
3956                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
3958             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
3965     If Not appendSelection Then pickCount = 0
3966     If pickCount < 0 Then Exit Sub
3967     If pickCount > 3 Then
3968         pickCount = -1
3969         Exit Sub
    End If
3971     Set pickEntities(pickCount) = entity
3972     pickAppends(pickCount) = appendSelection
3973     pickMarks(pickCount) = mark
3974     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
3980     If appendSelection Then
3981         Select4Grew = (after = before + 1)
    Else
3983         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
3992     If Not appendSelection Then Exit Function
3993     RecordMitigation "multiselect2-append-count", True
3994     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3995     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3996     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3997     If after <> before + 1 Then Exit Function
3998     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
3999     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
4005     If Not IsArray(matrix) Then Exit Function
4006     first = LBound(matrix)
4007     If UBound(matrix) - first < 12 Then Exit Function
4008     For i = 0 To 12
4009         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
4011     For i = 0 To 2
4012         For j = 0 To 2
4013             dot = 0#
4014             For k = 0 To 2
4015                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
4017             expected = 0#
4018             If i = j Then expected = 1#
4019             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
4022     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
4028     first = LBound(matrix)
4029     scaleFactor = CDbl(matrix(first + 12))
4030     For j = 0 To 2
4031         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
4033     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
4038     For i = LBound(values) To UBound(values)
4039         If i > LBound(values) Then text = text & ","
4040         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
4042     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
4046     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
4056     matrix = view.ModelToViewTransform.ArrayData
4057     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
4058     first = LBound(matrix)
4059     For i = 0 To 5
4060         ones = 0
4061         zeros = 0
4062         For j = 0 To 2
4063             If i < 3 Then
4064                 value = CDbl(matrix(first + 3 * i + j))
            Else
4066                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
4068             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
4069             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
4071         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
4073     For i = 0 To 2
4074         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
4081     first = LBound(matrix)
4082     For j = 0 To 2
4083         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
4085     For i = 0 To 2
4086         For j = 0 To 2
4087             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4090     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
4096     first = LBound(matrix)
4097     For i = 0 To 2
4098         For j = 0 To 2
4099             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4102     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
4106     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
4114     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
4119     For i = 0 To 2
4120         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
4122     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
4128     stored = record(key)
4129     If convert = 0 Then
4130         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
4132         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
4139     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
4141         Set curve = entity.GetCurve()
4142         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
4144             If curve.IsLine() Then
4145                 Set record = CreateObject("Scripting.Dictionary")
4146                 record("kind") = "line"
4147                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
4149                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
4151                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
4153                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
4156                 parameters = curve.CircleParams
4157                 Set record = CreateObject("Scripting.Dictionary")
4158                 record("kind") = "circle"
4159                 Set record("entity") = entity
4160                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
4162                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
4163                 record("radius") = CDbl(parameters(6))
4164                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
4166                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function ShiftPoint(ByVal point As Variant, ByVal shift As Variant) As Variant
4173     ShiftPoint = Array(CDbl(point(0)) + CDbl(shift(0)), CDbl(point(1)) + CDbl(shift(1)), CDbl(point(2)) + CDbl(shift(2)))
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal shift As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once moved by `shift`?
    Dim record As Object
4179     For Each record In mine
4180         If Not InsideBox(ShiftPoint(record("p0"), shift), box(1), box(2)) Then Exit Function
4181         If record("kind") = "line" Then
4182             If Not InsideBox(ShiftPoint(record("p1"), shift), box(1), box(2)) Then Exit Function
        End If
    Next record
4185     ComponentFits = True
End Function

Private Function AssemblyOwnPrefix(ByVal prefix As String, ByVal own As String) As Boolean
    Dim tail As String, i As Long
4190     If Len(own) = 0 Then Exit Function
4191     If StrComp(prefix, own, vbTextCompare) = 0 Then AssemblyOwnPrefix = True: Exit Function
4192     If StrComp(Left$(prefix, Len(own) + 1), own & "-", vbTextCompare) <> 0 Then Exit Function
4193     tail = Mid$(prefix, Len(own) + 2)
4194     If Len(tail) = 0 Then Exit Function
4195     For i = 1 To Len(tail)
4196         If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Exit Function
    Next i
4198     AssemblyOwnPrefix = True
End Function

Private Sub AddAssemblyEdges(ByVal view As Object, ByVal components As Variant, ByVal found As Collection, ByVal assemblyName As String)
    ' The drawing view of an assembly (D19a): IView.GetVisibleEntities2 takes the component whose edges are wanted (Nothing gives a part's), so each component
    ' the view shows is asked in turn (IView.GetVisibleComponents). components(k) = Array(name, low, high, shift) in meters: the component's box in the assembly
    ' and where its own origin stands there. The reported points are taken as assembly coordinates when they all lie in that box, else as the part's own
    ' coordinates moved by the shift (mitigation drawing-assembly-edges-part-space); when neither fits, the recipe fails naming the component.
    Dim shown As Variant, component As Variant, label As String, k As Long, which As Long, raw As Variant, mine As Collection, record As Object
    Dim shift As Variant, seen As String, viewName As String, moved As Boolean, box As Variant, size As Long, shownNames As String, shownCount As Long
    stepLabel = currentIdentity & ": AddAssemblyEdges GetName2"
4209     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
4211     shown = view.GetVisibleComponents()
4212     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
4214     For Each component In shown
4215         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
4217         shownNames = shownNames & CStr(component.Name2)
4218         shownCount = shownCount + 1
    Next component
4220     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
4221     seen = ","
4222     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
4224         label = CStr(component.Name2)
4225         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
        ' Only a prefix that is exactly the assembly's own name is removed: a component under any other prefix (sub-1/pin-1) is not top-level and never matches.
4227         If InStr(label, "/") > 0 Then
4228             If AssemblyOwnPrefix(Left$(label, InStr(label, "/") - 1), assemblyName) And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)
        End If
4230         size = Len(label)
4231         Do While size > 0
4232             If Mid$(label, size, 1) Like "#" Then
4233                 size = size - 1
            Else
4235                 Exit Do
            End If
        Loop
4238         If size > 0 And size < Len(label) Then
4239             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
4241         which = -1
4242         For k = 0 To UBound(components)
4243             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
4245         If which >= 0 Then
4246             box = components(which)
4247             label = CStr(components(which)(0))
4248             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
4250             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
4251             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
4252             Set mine = New Collection
4253             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
4255             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
4256             shift = Array(0#, 0#, 0#)
4257             moved = False
4258             If Not ComponentFits(mine, box, shift) Then
4259                 shift = box(3)
4260                 moved = True
4261                 If Not ComponentFits(mine, box, shift) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
4263             If moved Then
4264                 RecordMitigation "drawing-assembly-edges-part-space", True, True
4265                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
4267             For Each record In mine
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
4269                 record("askedComponent") = CStr(component.Name2)
4270                 record("edgeCount") = UBound(raw) - LBound(raw) + 1
4271                 record("edgeFrame") = IIf(moved, "component", "identity")
4272                 record("p0") = ShiftPoint(record("p0"), shift)
4273                 If record("kind") = "line" Then record("p1") = ShiftPoint(record("p1"), shift)
4274                 If record("kind") = "circle" Then record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(record("raw")(3)), CDbl(record("raw")(4)), CDbl(record("raw")(5)), CDbl(record("raw")(6)))
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
4276                 found.Add record
            Next record
        End If
    Next component
4280     For k = 0 To UBound(components)
4281         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingMissPoint(ByVal point As Variant) As String
4286     DrawingMissPoint = NumberList(Array(CDbl(point(0)) * 1000#, CDbl(point(1)) * 1000#, CDbl(point(2)) * 1000#))
End Function

Private Function DrawingMiss(ByVal view As Object, ByVal records As Collection, ByVal valueMm As Double) As String
    Dim record As Object, counts As Object, text As String, component As String, sampled As Long
4291     Set counts = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingMiss GetName2"
4293     text = "drawing: miss " & NumberList(Array(valueMm)) & ": " & view.GetName2()
4294     For Each record In records
4295         component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
4297         If Not counts.Exists(component) Then
4298             counts(component) = 0
4299             text = text & "; (" & component & ") " & CStr(record("edgeCount")) & " edges, frame " & record("edgeFrame") & ": "
        End If
4301         If sampled < 8 Then
4302             sampled = sampled + 1
4303             If counts(component) > 0 Then text = text & "; "
4304             text = text & DrawingMissPoint(record("model0"))
4305             If record("kind") = "line" Then text = text & "-" & DrawingMissPoint(record("model1"))
        End If
4307         counts(component) = counts(component) + 1
    Next record
4309     DrawingMiss = text
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String, Optional ByVal components As Variant, Optional ByVal assemblyName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails. An assembly's view is read component by component (AddAssemblyEdges).
    Dim matrix As Variant, raw As Variant, found As Collection, record As Object
    Dim convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
4319     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
4321     matrix = view.ModelToViewTransform.ArrayData
4322     drop = ViewDrop(view)
4323     Set found = New Collection
4324     If IsArray(components) Then
4325         AddAssemblyEdges view, components, found, assemblyName
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
4328         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
4329         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
4330         AddEdgeRecords found, raw
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
4333     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
4334     chosen = -1
4335     For convert = 0 To 1
4336         ok = True
4337         For Each record In found
4338             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
4339             If record("kind") = "line" Then
4340                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
4343         If ok Then
4344             chosen = convert
4345             Exit For
        End If
    Next convert
4348     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
4349     spaceName = IIf(chosen = 0, "model", "view")
4350     For Each record In found
4351         record("model0") = RecordPoint(record, "p0", chosen, matrix)
4352         If record("kind") = "line" Then record("model1") = RecordPoint(record, "p1", chosen, matrix)
    stepLabel = currentIdentity & ": DrawingEdges Exists"
4354         If Not record.Exists("edgeCount") Then
4355             record("edgeCount") = UBound(raw) - LBound(raw) + 1
4356             record("edgeFrame") = IIf(chosen = 0, "identity", "view inverse")
4357             record("askedComponent") = ""
        End If
4359         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
4360         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
4361         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
4364             axis = record("axis")
4365             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
4367             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
4368             If Abs(size - 1#) > 0.000001 Then
4369                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
4371                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
4373                 record("faceOn") = 0
            Else
4375                 record("faceOn") = -1
            End If
4377             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
4380     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
4386     For Each record In records
4387         If record("kind") = "line" Then
4388             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
4389                 Set PlanSingle = record
4390                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
4399     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
4401     For Each key In record.Keys
4402         If IsObject(record(key)) Then
4403             Set copy(key) = record(key)
        Else
4405             copy(key) = record(key)
        End If
    Next key
4408     copy("rung") = rung
4409     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
4415     For Each record In records
4416         If record("kind") = "circle" Then
4417             If record("faceOn") = 1 Then
4418                 centre = record("a")
4419                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
4421                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
4422                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
4432     For Each record In records
4433         If record("kind") = "line" Then
4434             a = record("a")
4435             b = record("b")
4436             runX = b(0) - a(0)
4437             runY = b(1) - a(1)
4438             size = Sqr(runX * runX + runY * runY)
4439             If size > 0.000000001 Then
4440                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
4441                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
4442                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
4443                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
4444                         Set PlanLine = record
4445                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
4456     For Each record In records
4457         If record("kind") = "circle" Then
4458             If NearFlat(record("a"), point) Then
4459                 Set PlanReference = record
4460                 Exit Function
            End If
        End If
    Next record
4464     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
4471     For Each record In records
4472         If record("kind") = "circle" Then
4473             If record("faceOn") = 0 Then
4474                 centre = record("a")
4475                 axisFlat = record("flatAxis")
4476                 runX = point(0) - centre(0)
4477                 runY = point(1) - centre(1)
4478                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
4480                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
4481                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
4492     dx = second(0) - first(0)
4493     dy = second(1) - first(1)
4494     length = Sqr(dx * dx + dy * dy)
4495     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
4496     Set lineRecord = PlanSingle(records, first, second)
4497     If Not lineRecord Is Nothing Then
4498         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4500         DimensionPlan.Add lineRecord
4501         Exit Function
    End If
4503     Set one = PlanReference(records, first, dx / length, dy / length)
4504     Set two = PlanReference(records, second, dx / length, dy / length)
4505     If Not one Is Nothing And Not two Is Nothing Then
4506         If Not one Is two Then
4507             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4509             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4511             DimensionPlan.Add two
4512             Exit Function
        End If
    End If
4515     Set lineRecord = PlanDiameter(records, first, second, length)
4516     If Not lineRecord Is Nothing Then
4517         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4519         DimensionPlan.Add lineRecord
4520         Exit Function
    End If
4522     Set one = PlanRim(records, first, dx / length, dy / length)
4523     Set two = PlanRim(records, second, dx / length, dy / length)
4524     If one Is Nothing And two Is Nothing Then Exit Function
4525     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
4526     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
4527     If one Is Nothing Or two Is Nothing Then Exit Function
4528     If one("entity") Is two("entity") Then Exit Function
4529     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4531     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4533     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
4537     On Error GoTo Failed
4538     Pick entity, appendSelection, 0
4539     TryPick = True
4540     Exit Function
Failed:
4542     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
4548     For Each record In plan
4549         If Len(kinds) > 0 Then kinds = kinds & "+"
4550         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
4553     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
4555     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4557     doc.ClearSelection2 True
4558     Set pickView = view
4559     i = 0
4560     For Each record In plan
4561         If Not TryPick(record("entity"), i > 0) Then
4562             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
4564             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
4565             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
4567         i = i + 1
    Next record
4569     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
4571     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
4573     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
4575     Set display = doc.AddDimension2(textX, textY, 0#)
4576     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
4578     Set dimensionValue = display.GetDimension2(0)
4579     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
4581     measured = dimensionValue.SystemValue / 0.001
4582     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4584     doc.ClearSelection2 True
4585     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
4591     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
4593     Set view = drawingInterface.GetFirstView()
4594     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
4596         Set display = view.GetFirstDisplayDimension5()
4597         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
4599             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
4600             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
4602             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
4604             If seen.Exists(key) Then
4605                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
4608                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
4611             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
4614         Set view = view.GetNextView()
    Loop
4616     For i = LBound(expected) To UBound(expected)
4617         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
4619         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
4620         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
4622             seen.Remove key
        Else
4624             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
4628     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
4629     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
4636     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
4638     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
4639     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
4641     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
4642     If Err.Number = 0 Then SaveFile path
4643     failureNumber = Err.Number
4644     failure = Err.Description
4645     failingStep = stepLabel
4646     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
4648     app.SetUserPreferenceIntegerValue swDxfVersion, previous
4649     stepLabel = failingStep
4650     On Error GoTo 0
4651     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
4652     stepLabel = currentIdentity & ": DXF file check"
4653     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
4655     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
4657     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
4659     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
