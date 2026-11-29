Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.11.29.1 (the drawings package). It opens the parts read-only and never writes into that folder.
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
' Fixture Builder version 2026.11.29.1 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.29.1"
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
124     On Error GoTo Fatal
125     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
128     target = PackageOutputRoot()
129     finalMessage = PersonalPathReason(target)
130     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
132     Set app = Application.SldWorks
133     Set fs = CreateObject("Scripting.FileSystemObject")
134     runFolder = PackageNewestRun(target)
135     If Not IsUnattended() Then
136         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
138     runFolder = Trim$(runFolder)
139     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
140         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
142     If Len(runFolder) = 0 Then
143         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
144         Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
147     finalMessage = PackageRunFolderReason(runFolder)
148     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
150     If Not fs.FolderExists(runFolder) Then
151         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
152         GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
155     chosenFolder = runFolder
156     hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)
157     runFolder = PackageDescend(chosenFolder, descendNote, hideNames)
158     If Len(descendNote) > 0 Then
159         finalMessage = PackageRunFolderReason(runFolder)
160         If Len(finalMessage) > 0 Then GoTo Cleanup
        ' A personal run: no folder name in the log.
162         If Not hideNames Then
163             If Len(PersonalWhy(runFolder, True)) > 0 Then runFolder = PackageDescend(chosenFolder, descendNote, True)
        End If
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
168     finalMessage = PackageRunFolderNotice(runFolder, personalNote)
169     If Len(finalMessage) > 0 Then GoTo Cleanup
170     finalMessage = PackageTemplateRefusal()
171     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
173     noticeNote = NoticeStep(False)
174     If Len(noticeNote) = 0 Then
175         finalMessage = "Canceled at the user name notice. Nothing was drawn."
176         GoTo Cleanup
    End If
178     For i = 2 To 5
179         rbStatus(i) = ""
    Next i
181     sweepEmptied = ""
182     privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
183     Set nameHolds = CreateObject("Scripting.Dictionary")
184     Set nameFound = CreateObject("Scripting.Dictionary")
185     namesAllowed = False
186     privateKept = False
187     privateCount = 0
188     privateIds = ""
189     privateStuck = ""
190     sweepEmptiedCount = 0
191     sweepListFailed = False
192     sweepAnsiSkipped = False
193     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
195     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
196     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
198     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
200     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
201     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
203     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
205     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
206     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
208     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
210     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
211     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
213     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
215     revision = app.RevisionNumber()
216     pieces = Split(revision, ".")
217     swMajor = CLng(pieces(0))
218     version = CStr(CLng(pieces(0)) + 1992)
219     build = "0"
220     If UBound(pieces) > 0 Then
221         build = pieces(1)
222         For i = 2 To UBound(pieces)
223             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
227     EnsureFolder fs, target
228     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
230     folder = fs.BuildPath(target, outName)
231     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
233     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
234         attempt = attempt + 1
235         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
237         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
240     fs.CreateFolder folder
241     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
243     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
245     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder)) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
246     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
247     If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
248     If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
249     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
250     For i = 0 To PackageCount() - 1
251         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
254     NameFinish folder
255     If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
256     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
258     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
259     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
260     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
262     swept = True
263     sweepNotes = PrivacySweep(folder)
264     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
265     zipMade = False
266     If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)        ' a folder that could not be checked, or that still holds a private file, is never zipped
267     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
269     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
270     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
271     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
273     AppendLog folder, "setup", "finish", 0, 0, finishText
274     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
277     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
278     On Error Resume Next
279     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
280     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
281     Resume Cleanup
Cleanup:
283     On Error Resume Next
284     Err.Clear
    stepLabel = currentIdentity & ": main DeleteFolder"
286     If Len(scanTempDir) > 0 Then CreateObject("Scripting.FileSystemObject").DeleteFolder scanTempDir, True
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
1240     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1241     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
1243     outline = activeView.GetOutline()
1244     rung = PackageRung(plan)
1245     If Len(rung) > 0 Then RecordMitigation rung, True, True
1246     On Error Resume Next
1247     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1248     failureNumber = Err.Number
1249     failure = Err.Description
1250     Err.Clear
1251     On Error GoTo 0
1252     If failureNumber <> 0 Then
1253         found = InStr(1, failure, "measured ", vbTextCompare)
1254         stopAt = 0
1255         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1257         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1258             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1260         Err.Raise failureNumber, , failure
    End If
1262     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1263     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
1267         For k = 1 To plan.Count
1268             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
1271         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1272         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
1275     For k = 0 To plan.Count - 1
1276         If k > 0 Then text = text & " + "
1277         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
1280     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1287     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1288     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1289     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1290     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1291     For a = 0 To 1
1292         For b = 0 To 1
1293             For c = 0 To 1
1294                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1295                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1299     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1305     first = LBound(matrix)
1306     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1307     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1308     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
1320     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
1322     matrix = source.ModelToViewTransform.ArrayData
1323     For i = 0 To 2
1324         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
1327     outline = source.GetOutline()
1328     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1329     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1330     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1331     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1332     If PackageBoxFits(matrix, outline) Then
1333         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1337         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
1339         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1340         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1341         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1342         matrix = fitted
1343         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1345     For side = 0 To 1
1346         For i = 0 To 2
1347             point(i) = middle(i)
        Next i
1349         point(cutAxis) = coordinate * 0.001
1350         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1351         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1353     If vertical Then
1354         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1355         firstX = endPoint(0)(0)
1356         secondX = endPoint(0)(0)
1357         firstY = bottomEdge - SECTION_MARGIN
1358         secondY = topEdge + SECTION_MARGIN
    Else
1360         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1361         firstX = leftEdge - SECTION_MARGIN
1362         secondX = rightEdge + SECTION_MARGIN
1363         firstY = endPoint(0)(1)
1364         secondY = endPoint(0)(1)
    End If
1366     placeX = fractionX * packageSheetW
1367     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
1369     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
1371     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1373     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
1375     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1376     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1378     readText = ""
1379     On Error Resume Next
1380     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
1382     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
1384     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
1386     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1387     If Err.Number <> 0 Then
1388         readText = ""
1389         Err.Clear
    End If
1391     On Error GoTo 0
1392     If Len(readText) = 0 Then
1393         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1395         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1398     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1400         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1402         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
1404         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1406         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1407         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
1410     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1411     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1413     doc.ClearSelection2 True
1414     PackageCheckScale created, "section", 0#, 0#
1415     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
1417     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
1419     Set sectionData = created.GetSection()
1420     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
1422     labelText = CStr(sectionData.GetLabel())
1423     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1424     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
1426     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1432     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1433     If Len(listing) = 0 Then listing = "no dimensions"
1434     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1440     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
1442     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
1444     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
1446     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1447         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1449     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1455     shown = False
1456     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
1458     Set titleBlock = packageSheetObject.TitleBlock
1459     If Err.Number <> 0 Then
1460         Err.Clear
1461         Set titleBlock = Nothing
    End If
1463     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1465         notes = titleBlock.GetNotes()
1466         If Err.Number <> 0 Then
1467             Err.Clear
1468             notes = Empty
        End If
    End If
1471     On Error GoTo 0
1472     If Not titleBlock Is Nothing Then
1473         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1475         For Each key In packageTitle.Keys
1476             found = False
1477             If IsArray(notes) Then
1478                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1480                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1483             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1487     For Each key In packageTitle.Keys
1488         If Len(names) > 0 Then names = names & ", "
1489         names = names & CStr(key)
    Next key
1491     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1493         RecordMitigation "title-block-property-only", True, True
1494         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1495         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1497         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1502     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1506     Select Case index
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
1521     Select Case index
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
1537     PackageExtension = ".sldprt"
1538     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1544     PackageDocType = swDocPART
1545     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1550     Select Case index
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
1565     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1570     Select Case index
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
1585     Select Case index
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
1600     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1601     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1602     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1603     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1604     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1605     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1606     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1607     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1608     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1609     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1610     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1611     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1615     PackageProperty "Title", "F04a drawing"
1616     PackageProperty "DrawnBy", "Fixture Builder"
1617     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1621     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1622     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1623     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1624     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1625     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1626     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1627     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1628     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1629     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1630     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1631     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1635     PackageProperty "Title", "D04a drawing"
1636     PackageProperty "DrawnBy", "Fixture Builder"
1637     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1641     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1642     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1643     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1644     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1645     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1646     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1647     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1648     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1649     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1650     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1651     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1652     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1656     PackageProperty "Title", "D06a drawing"
1657     PackageProperty "DrawnBy", "Fixture Builder"
1658     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1662     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1663     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1664     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1665     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1666     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1667     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1668     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1669     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1670     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1671     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1672     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1673     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1677     PackageProperty "Title", "P03a drawing"
1678     PackageProperty "DrawnBy", "Fixture Builder"
1679     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1683     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1684     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1685     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1686     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1687     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1688     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1689     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1690     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1691     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1692     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1693     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1694     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1698     PackageProperty "Title", "P03b drawing"
1699     PackageProperty "DrawnBy", "Fixture Builder"
1700     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1704     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1705     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1706     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1707     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1708     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1709     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1710     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1711     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1712     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1713     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1714     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1715     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1716     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1720     PackageProperty "Title", "P07a drawing"
1721     PackageProperty "DrawnBy", "Fixture Builder"
1722     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1726     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1727     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1728     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1729     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1730     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1731     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1732     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1733     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1734     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1735     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1736     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1740     PackageProperty "Title", "P08a drawing"
1741     PackageProperty "DrawnBy", "Fixture Builder"
1742     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1746     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1747     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1748     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1749     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1750     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1751     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1752     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1753     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1754     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1755     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1756     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1757     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1761     PackageProperty "Title", "P06a drawing"
1762     PackageProperty "DrawnBy", "Fixture Builder"
1763     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1767     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1768     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1769     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1770     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1771     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1772     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1773     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1774     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1775     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1776     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1777     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1778     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1782     PackageProperty "Title", "P06b drawing"
1783     PackageProperty "DrawnBy", "Fixture Builder"
1784     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
1788     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
1789     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
1790     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1791     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1792     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1793     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1794     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1795     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
1796     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
1797     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1798     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
1799     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
1800     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
1804     PackageProperty "Title", "F10a drawing"
1805     PackageProperty "DrawnBy", "Fixture Builder"
1806     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
1810     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1" Or Len(Trim$(Environ$("SESSIONNAME"))) = 0 Or LCase$(Trim$(Environ$("SESSIONNAME"))) = "services")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
1816     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
1818     parent = fs.GetParentFolderName(path)
1819     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
1821     fs.CreateFolder path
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
1835     On Error Resume Next
1836     If variable = "MYDOCUMENTS" Then
1837         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
1839         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
1840         If value = "%" & variable & "%" Then value = ""
    End If
1842     If Err.Number <> 0 Then value = ""
1843     Err.Clear
1844     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
1849     pub = Replace(EnvText("PUBLIC"), "/", "\")
1850     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
1851         pub = Left$(pub, Len(pub) - 1)
    Loop
1853     If Len(pub) = 0 Then
1854         result = "C:\FixtureBuilder"
    Else
1856         result = pub & "\Documents\FixtureBuilder"
    End If
1858     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
1862     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
1870     inside = (Len(user) >= 3)
1871     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
1872     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
1876     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
1882     If Len(needle) > 0 Then
1883         pos = InStr(1, text, needle, vbBinaryCompare)
1884         Do While pos > 0 And Not found
1885             before = ""
1886             after = ""
1887             If pos > 1 Then before = Mid$(text, pos - 1, 1)
1888             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
1889             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
1890             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
1893     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
1898     If Len(needle) > 0 Then hit = (part = needle)
1899     If Len(needle) > 0 And Not hit Then
1900         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
1902     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
1907     p = LCase$(Replace(Trim$(path), "/", "\"))
1908     Do While Len(p) > 0 And Right$(p, 1) = "\"
1909         p = Left$(p, Len(p) - 1)
    Loop
1911     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
1915     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
1920     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
1921     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
1925     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
1932     t = Trim$(path)
1933     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
1943     p = NormalPath(path)
1944     profile = NormalPath(EnvText("USERPROFILE"))
1945     names(0) = LCase$(EnvText("USERNAME"))
1946     names(1) = LeafOf(profile)
1947     machines(0) = LCase$(EnvText("COMPUTERNAME"))
1948     machines(1) = LCase$(EnvText("USERDOMAIN"))
1949     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
1950     roots(0) = NormalPath(EnvText("OneDrive"))
1951     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
1952     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
1953     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
1954     parts = Split(p, "\")
1955     If identity Then
1956         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
1958     If Len(why) = 0 And identity Then
1959         For k = 0 To 3
1960             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
1963     If Len(why) = 0 And identity Then
1964         For k = 0 To 1
1965             If Len(names(k)) > 0 Then
1966                 For i = 0 To UBound(parts)
1967                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
1972     If Len(why) = 0 And identity Then
1973         For k = 0 To 2
1974             For i = 0 To UBound(parts)
1975                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
1979     If Len(why) = 0 And identity Then
1980         For i = 0 To UBound(parts)
1981             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
1984     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
1985     If Len(why) = 0 Then
1986         For i = 0 To UBound(parts) - 1
1987             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
1992     If Len(why) = 0 Then
1993         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
1995     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
2000     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
2001     If Len(why) = 0 Then
2002         PersonalPathReason = ""
    Else
2004         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
2010     why = PersonalWhy(path, True)
2011     If Len(why) = 0 Then
2012         PersonalTemplateReason = ""
    Else
2014         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
2022     For i = 1 To Len(text)
2023         ch = Mid$(text, i, 1)
2024         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
2025         result = result & ch
    Next i
2027     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
2032     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
2038     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
2044     result = text
2045     If Len(needle) > 0 Then
2046         If NameInsideComponents(LCase$(needle)) Then
2047             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
2048             result = regex.Replace(result, "$1" & marker)
        Else
2050             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
2051             result = regex.Replace(result, "$1" & marker)
        End If
    End If
2054     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
2065     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
2066     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
2067     result = text
2068     Set regex = CreateObject("VBScript.RegExp")
2069     regex.Global = True
2070     regex.IgnoreCase = True
2071     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2072     result = regex.Replace(result, "$1<user>$2<path>")
2073     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
2074     result = regex.Replace(result, "$1<user>")
2075     roots(0) = EnvText("USERPROFILE")
2076     roots(1) = EnvText("OneDrive")
2077     roots(2) = EnvText("OneDriveCommercial")
2078     roots(3) = EnvText("MYDOCUMENTS")
2079     roots(4) = EnvText("OneDriveConsumer")
2080     For k = 0 To 4
2081         If Len(roots(k)) > 0 Then
2082             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2083             result = regex.Replace(result, "<user>$1<path>")
2084             regex.Pattern = RootPattern(roots(k))
2085             result = regex.Replace(result, "<user>")
        End If
    Next k
2088     names(0) = EnvText("USERNAME")
2089     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2091     If Len(names(1)) > Len(names(0)) Then
2092         swap = names(0)
2093         names(0) = names(1)
2094         names(1) = swap
    End If
2096     machines(0) = EnvText("COMPUTERNAME")
2097     machines(1) = EnvText("USERDOMAIN")
2098     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2099     For k = 0 To 1
2100         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2102     For k = 0 To 2
2103         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2105     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2106     result = regex.Replace(result, "$1<share>")
2107     PrivacyScrub = result
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2112     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2118     On Error Resume Next
2119     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
2121     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
2123     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2124     If Err.Number <> 0 Then ZipReady = False
2125     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2131     On Error Resume Next
2132     Set fs = CreateObject("Scripting.FileSystemObject")
2133     If fs.FileExists(errorFile) Then
2134         Set stream = fs.OpenTextFile(errorFile, 1)
2135         text = stream.ReadAll
2136         stream.Close
    End If
2138     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2139     If Len(text) > 300 Then text = Left$(text, 300)
2140     If Len(text) = 0 Then text = "no error text"
2141     ZipErrorHead = PrivacyScrub(text)
2142     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2148     On Error Resume Next
2149     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2151     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2153     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2154     Err.Clear
End Sub

Private Function ScanTempInFolder(ByVal folder As String) As Boolean
    Dim fs As Object, item As Object
2159     On Error GoTo Failed
2160     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
2162     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
2164         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    Next item
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
2167     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
2169         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    stepLabel = currentIdentity & ": ScanTempInFolder Path"
2171         If ScanTempInFolder(item.Path) Then ScanTempInFolder = True: Exit Function
    Next item
2173     Exit Function
Failed:
2175     ScanTempInFolder = True
End Function

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
2182     ZipRemoveOld folder
2183     quotedFolder = Replace(folder, "'", "''")
2184     quotedZip = Replace(folder & ".zip", "'", "''")
2185     quotedError = Replace(errorFile, "'", "''")
2186     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
2190     code = CreateObject("WScript.Shell").Run(command, 0, True)
2191     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
2193     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2201     On Error GoTo Failed
2202     zipPath = folder & ".zip"
2203     Set fs = CreateObject("Scripting.FileSystemObject")
2204     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
2206     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
2208     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
2210     stream.Close
2211     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2213     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2215     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2217     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
2219     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2220     started = Now
2221     lastSize = -1
2222     Do While DateDiff("s", started, Now) < 120
2223         pause = Timer + 0.25
2224         Do While Timer >= pause - 0.25 And Timer < pause
2225             DoEvents
        Loop
2227         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
2229         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
2231         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
2233             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2234             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
2236                 If innerSpace.Items.Count >= wanted And size > 22 Then
2237                     If size = lastSize Then steady = steady + 1 Else steady = 0
2238                     If steady >= 8 Then
2239                         complete = True
2240                         Exit Do
                    End If
                End If
            End If
        End If
2245         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2248     ZipWithShell = complete And ZipReady(zipPath)
2249     Exit Function
Failed:
2251     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2257     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
2259         If mitigations.Exists(CStr(itemName)) Then
2260             If Len(text) > 0 Then text = text & " "
2261             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2264     ZipMitigationLine = "mitigations: " & text
End Function

Private Function PrivateRunExtra(ByVal folder As String) As String
    ' "" when the folder holds exactly the files a personal run may zip (results.json, FixtureDrawings.log) and no subfolder; else the other names
    ' (names only), or "a folder that could not be listed".
    Dim fs As Object, item As Object, names As String, leaf As String
2271     On Error GoTo unreadable
2272     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2274     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2276         leaf = LCase$(CStr(item.Name))
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2278         If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name)
    Next item
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2281     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2283         names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name) & " (a folder)"
    Next item
2285     PrivateRunExtra = names
2286     Exit Function
unreadable:
2288     PrivateRunExtra = "a folder that could not be listed"
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String, extra As String
2297     zipPath = folder & ".zip"
2298     errorFile = folder & "-zip-error.txt"
2299     On Error Resume Next
2300     ZipRemoveOld folder
    ' A personal run (the drawings package, after OK): every drawing is private and was moved out, so the folder must hold exactly results.json and
    ' FixtureDrawings.log. Checked before every zip route (both Compress-Archive tries and the Shell.Application fallback zip the whole folder):
    ' anything else there, or a folder that cannot be listed, means no zip.
2304     If ScanTempInFolder(folder) Then
2305         AppendLog folder, "setup", "zip", 0, 0, "zip refused: scan temp in output folder"
2306         Exit Function
    End If
2308     If Len(privateStuck) > 0 Then Exit Function
2309     If privateRun And Not namesAllowed Then
2310         extra = PrivateRunExtra(folder)
2311         If Len(extra) > 0 Then
2312             AppendLog folder, "setup", "zip", 0, 0, "zip: not made: on a personal run the folder may hold only results.json and FixtureDrawings.log; it also holds " & extra
2313             privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & extra
2314             MakeZip = False
2315             Exit Function
        End If
    End If
2318     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
2319     Err.Clear
2320     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
2321     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
2323     app.CloseAllDocuments True
2324     Err.Clear
2325     If ZipPowerShell(folder, errorFile) Then
2326         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
2327         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
2328         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
2329         MakeZip = True: Exit Function
    End If
2331     Err.Clear
2332     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
2333     RecordMitigation "zip-shell-application", True, True
2334     If ZipWithShell(folder) Then
2335         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
2336         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
2337         MakeZip = True
    Else
2339         Err.Clear
2340         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
2342     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
2347     needle = """status"":" & Quote(status) & ",""error"""
2348     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
2354     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
2355     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
2360     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
2362     TryTopologySelect = topology.Select4(appendSelection, data)
2363     Exit Function
Failed:
2365     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
2370     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
2371     mitigations(itemName) = mitigations(itemName) + 1
2372     If primaryFailed Then
2373         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
2374         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
2375         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
2381     For Each itemName In mitigations.Keys
2382         If Len(entries) > 0 Then entries = entries & " "
2383         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
2384         If primaryFailures.Exists(itemName) Then
2385             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2388     If Len(entries) = 0 Then entries = "none"
2389     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
2394     For Each itemName In mitigations.Keys
2395         If Len(entries) > 0 Then entries = entries & ","
2396         counts = "{""count"":" & CStr(mitigations(itemName))
2397         If primaryFailures.Exists(itemName) Then
2398             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
2400         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
2402     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
2407     Set fs = CreateObject("Scripting.FileSystemObject")
2408     If Len(tried) > 0 Then tried = tried & "; "
2409     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
2411     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
2418     Set fs = CreateObject("Scripting.FileSystemObject")
2419     Select Case kind
        Case "part"
2421             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
2423             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
2425             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
2427     If Len(override) > 0 Then
2428         candidate = TryTemplate(override, tried)
2429         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2432     defaultTemplate = app.GetUserPreferenceStringValue(preference)
2433     If Len(defaultTemplate) > 0 Then
2434         candidate = TryTemplate(defaultTemplate, tried)
2435         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2438     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
2440     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2442     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2444     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2446     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2448     extension = fs.GetExtensionName(filename)
2449     For Each folder In Split(folders, ";")
2450         folder = Trim$(CStr(folder))
2451         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2453             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
2454             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2456             match = fs.BuildPath(folder, "*." & extension)
2457             If Len(tried) > 0 Then tried = tried & "; "
2458             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
2460             If fs.FolderExists(folder) Then
2461                 match = Dir$(match)
2462                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2464                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
2465                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
2466                     match = Dir$()
                Loop
            End If
        End If
    Next folder
2471     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
2475     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
2481     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
2482     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
2483     ExportGuard path
2484     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
2489     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
2491     ext = LCase$(fs.GetExtensionName(path))
2492     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
2494     If Not fs.FileExists(path) Then Exit Sub
2495     On Error Resume Next
2496     If ext = "dxf" Then
2497         text = SweepRead(path)
2498         If Err.Number = 0 Then
2499             cleaned = PrivacyScrub(text)
2500             If cleaned <> text Then SweepWrite path, cleaned
        End If
    Else
2503         problem = PdfGuard(path)
    End If
2505     If Err.Number <> 0 Then
2506         problem = "could not be checked"
2507         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
2509     Err.Clear
2510     On Error GoTo 0
2511     If Len(problem) > 0 Then
2512         If ext = "pdf" Then
2513             privateKept = True
2514             pdfPrivateReason = problem
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
2516             NameHold fs.GetFileName(path), problem
2517             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & problem & "; held for the final privacy decision"
2518             Exit Sub
        End If
2520         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
2521         stepLabel = currentIdentity & ": pdf privacy check"
2522         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Sub NameHold(ByVal leaf As String, ByVal reason As String, Optional ByVal rawNames As String = "")
2527     If nameHolds Is Nothing Then Set nameHolds = CreateObject("Scripting.Dictionary")
2528     If nameHolds.Exists(leaf) Then
2529         If InStr(CStr(nameHolds(leaf)), reason) = 0 Then nameHolds(leaf) = CStr(nameHolds(leaf)) & "; " & reason
    Else
2531         nameHolds(leaf) = reason
    End If
2533     If nameFound Is Nothing Then Set nameFound = CreateObject("Scripting.Dictionary")
2534     If Len(rawNames) = 0 Then rawNames = NameValues(reason)
2535     If nameFound.Exists(leaf) Then
2536         If Len(rawNames) > 0 And InStr(CStr(nameFound(leaf)), rawNames) = 0 Then nameFound(leaf) = CStr(nameFound(leaf)) & IIf(Len(CStr(nameFound(leaf))) > 0, ", ", "") & rawNames
    Else
2538         nameFound(leaf) = rawNames
    End If
End Sub

Private Function PersonalNameList(ByVal path As String) As String
    Dim regex As Object, item As Object, words As Variant, word As Variant, result As String, data As String
2544     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PersonalNameList Global"
2546     regex.Global = True
    stepLabel = currentIdentity & ": PersonalNameList IgnoreCase"
2548     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PersonalNameList Pattern"
2550     regex.Pattern = "(^|[\\/])Users[\\/]([^\\/]+)"
    stepLabel = currentIdentity & ": PersonalNameList Execute"
2552     For Each item In regex.Execute(path)
    stepLabel = currentIdentity & ": PersonalNameList SubMatches"
2554         word = CStr(item.SubMatches(1))
2555         If InStr("|public|default|all users|shared|", "|" & LCase$(CStr(word)) & "|") = 0 Then result = CStr(word)
    Next item
2557     data = AsciiLower(BytesAsLatin1(path, "utf-8"))
2558     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2559     For Each word In words
2560         If Len(CStr(word)) > 0 Then
2561             If NeedleInBytes(data, AsciiLower(BytesAsLatin1(CStr(word), "utf-8")), False, NameInsideComponents(LCase$(CStr(word)))) Then
2562                 If InStr(1, result, CStr(word), vbTextCompare) = 0 Then result = result & IIf(Len(result) > 0, ", ", "") & CStr(word)
            End If
        End If
    Next word
2566     PersonalNameList = result
End Function

Private Function NameValues(ByVal reason As String) As String
    Dim words As Variant, kinds As Variant, k As Long, result As String, seen As Object
2571     Set seen = CreateObject("Scripting.Dictionary")
2572     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2573     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2574     For k = 0 To 4
2575         If Len(CStr(words(k))) > 0 And InStr(reason, CStr(kinds(k))) > 0 Then
2576             If Not seen.Exists(CStr(words(k))) Then
2577                 seen.Add CStr(words(k)), True
2578                 If Len(result) > 0 Then result = result & ", "
2579                 result = result & CStr(words(k))
            End If
        End If
    Next k
2583     NameValues = result
End Function

Private Function PlainPlace(ByVal reason As String) As String
    Dim note As Variant, parts As Variant, where As String, kinds As String, place As String
    Dim labels As String, joined As String, values As Variant, k As Long, result As String, seen As Object
2589     Set seen = CreateObject("Scripting.Dictionary")
2590     For Each note In Split(reason, "; ")
2591         parts = Split(CStr(note), " held ", 2)
2592         where = parts(0): kinds = ""
2593         If UBound(parts) > 0 Then kinds = " / " & parts(1) & " / "
2594         Select Case where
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
2605         labels = ""
2606         If InStr(kinds, " / user name / ") > 0 Then labels = labels & "|your name"
2607         If InStr(kinds, " / profile folder / ") > 0 Then labels = labels & "|your profile folder name"
2608         If InStr(kinds, " / computer name / ") > 0 Then labels = labels & "|computer name"
2609         If InStr(kinds, " / domain / ") > 0 Then labels = labels & "|domain name"
2610         If InStr(kinds, " / logon server / ") > 0 Then labels = labels & "|logon server name"
2611         joined = ""
2612         If Len(labels) > 0 Then
2613             values = Split(Mid$(labels, 2), "|")
2614             For k = 0 To UBound(values)
2615                 If k > 0 Then
2616                     If k = UBound(values) Then
2617                         joined = joined & " and "
                    Else
2619                         joined = joined & ", "
                    End If
                End If
2622                 joined = joined & values(k)
            Next k
        End If
2625         If Len(joined) > 0 And joined <> "your name" Then place = place & ": " & joined
    stepLabel = currentIdentity & ": PlainPlace Exists"
2627         If Not seen.Exists(place) Then
    stepLabel = currentIdentity & ": PlainPlace Add"
2629             seen.Add place, True
2630             If Len(result) > 0 Then result = result & "; "
2631             result = result & place
        End If
    Next note
2634     PlainPlace = result
End Function

Private Sub NameFinish(ByVal folder As String)
    Dim tail As String, rowPos As Long, mitigationPos As Long, activeCount As Long, rowAllowed As Boolean
    Dim fs As Object, key As Variant, listing As String, count As Long, answer As Long, regex As Object, rows As Object, row As Object, leafRx As Object, leaf As Object, held As Boolean, prefix As String, updated As String, target As String, reason As String, destination As String, number As Long, moves As Object, movedKey As Variant
2640     Set fs = CreateObject("Scripting.FileSystemObject")
2641     namesAllowed = False
2642     If nameHolds Is Nothing Then Exit Sub
2643     For Each key In nameHolds.Keys
2644         If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then
2645             activeCount = activeCount + 1
2646             If Len(CStr(nameFound(key))) > 0 Then
2647                 count = count + 1
2648                 If count <= 15 Then listing = listing & CStr(key) & ": " & CStr(nameFound(key)) & " (" & PlainPlace(CStr(nameHolds(key))) & ")" & vbCrLf
            End If
        End If
    Next key
2652     If activeCount = 0 Then Exit Sub
2653     If count > 15 Then listing = listing & "+" & CStr(count - 15) & " more" & vbCrLf
    ' This one window deliberately displays names. No name list goes through a log or result writer.
2655     If count > 0 And Not IsUnattended() Then answer = CreateObject("WScript.Shell").Popup("These files still contain your name as SolidWorks wrote it:" & vbCrLf & listing & vbCrLf & "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload." & vbCrLf & "Cancel: keep them out of the zip, in the -private folder next to it (not deleted).", 120, "SolidWorks fixtures", vbOKCancel + vbDefaultButton2 + vbInformation)
2656     If answer = -1 Then AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: no answer in 120 s, kept private"
2657     namesAllowed = (answer = vbOK)
2658     listing = ""
2659     For Each key In nameHolds.Keys
2660         If fs.FileExists(fs.BuildPath(folder, CStr(key))) And Len(CStr(nameFound(key))) > 0 Then listing = listing & IIf(Len(listing) > 0, ", ", "") & CStr(key)
    Next key
2662     If count > 0 Then
2663         If namesAllowed Then
2664             AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: allowed for " & CStr(count) & " file(s); " & listing
        Else
2666             AppendLog folder, "setup", "name opt-in", 0, 0, "not allowed, " & CStr(count) & " file(s) kept private; " & listing
        End If
    End If
2669     Set regex = CreateObject("VBScript.RegExp")
2670     regex.Global = True
2671     regex.Pattern = "\{""id"":""([^""]+)"",""status"":""ok"",""error"":""[^""]*"",""files"":\[[^\]]*\]"
2672     Set rows = regex.Execute(resultRows)
2673     Set leafRx = CreateObject("VBScript.RegExp")
2674     leafRx.Global = True
2675     leafRx.Pattern = """([^""]+)"""
2676     For Each row In rows
2677         prefix = row.Value
2678         listing = Mid$(prefix, InStr(prefix, """files"":") + 8)
2679         held = False
2680         rowAllowed = namesAllowed
2681         reason = ""
2682         For Each leaf In leafRx.Execute(listing)
2683             key = CStr(leaf.SubMatches(0))
2684             If nameHolds.Exists(key) Then
2685                 held = True
2686                 If InStr(reason, CStr(nameHolds(key))) = 0 Then reason = reason & IIf(Len(reason) > 0, "; ", "") & CStr(nameHolds(key))
2687                 If Len(CStr(nameFound(key))) = 0 Then rowAllowed = False
            End If
        Next leaf
2690         If held Then
2691             If rowAllowed Then
2692                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept as written: the volunteer allowed their name (pdf " & reason & ")"
2693                 RecordMitigation "name-allowed", False, True
2694                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "mitigations: name-allowed=1"
2695                 rowPos = InStr(resultRows, prefix)
2696                 mitigationPos = InStr(rowPos + Len(prefix), resultRows, """mitigations"":{") + Len("""mitigations"":{")
2697                 If mitigationPos > Len("""mitigations"":{") Then
2698                     tail = Mid$(resultRows, mitigationPos)
2699                     resultRows = Left$(resultRows, mitigationPos - 1) & """name-allowed"":{""count"":1}" & IIf(Left$(tail, 1) = "}", "", ",") & tail
                End If
            Else
2702                 On Error GoTo MoveFailed
2703                 Set moves = Nothing
2704                 target = folder & "-private"
2705                 If Not fs.FolderExists(target) Then fs.CreateFolder target
2706                 Set moves = CreateObject("Scripting.Dictionary")
2707                 updated = prefix
2708                 For Each leaf In leafRx.Execute(listing)
2709                     key = CStr(leaf.SubMatches(0))
2710                     destination = fs.BuildPath(target, CStr(key))
2711                     number = 2
2712                     Do While fs.FileExists(destination)
2713                         destination = fs.BuildPath(target, fs.GetBaseName(CStr(key)) & " (" & CStr(number) & ")." & fs.GetExtensionName(CStr(key)))
2714                         number = number + 1
                    Loop
2716                     fs.MoveFile fs.BuildPath(folder, CStr(key)), destination
2717                     moves.Add CStr(key), destination
2718                     updated = Replace(updated, Quote(CStr(key)), Quote(fs.GetFileName(destination) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"))
                Next leaf
2720                 updated = Replace(updated, "{""id"":", "{""private"":true,""id"":")
2721                 resultRows = Replace(resultRows, prefix, updated)
2722                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept private: the pdf " & reason & "; moved to " & fs.GetFileName(target) & "; not in the zip and not published"
2723                 NamePrivateCount CStr(row.SubMatches(0))
            End If
        End If
NameNextRow:
2727         On Error GoTo 0
    Next row
2729     For Each key In nameHolds.Keys
2730         If Not namesAllowed Or Len(CStr(nameFound(key))) = 0 Then
2731             If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & CStr(key)
        End If
    Next key
2734     resultRows = Replace(resultRows, """name_opt_in"":false", """name_opt_in"":" & IIf(namesAllowed, "true", "false"))
2735     WriteUtf8 fs.BuildPath(folder, "results.json"), "[" & resultRows & "]"
2736     Exit Sub
MoveFailed:
2738     reason = Err.Description
2739     On Error Resume Next
2740     If Not moves Is Nothing Then
2741         For Each movedKey In moves.Keys
2742             fs.MoveFile CStr(moves(movedKey)), fs.BuildPath(folder, CStr(movedKey))
        Next movedKey
    End If
2745     On Error GoTo 0
2746     updated = Left$(prefix, InStr(prefix, Quote("files") & ":") + Len(Quote("files") & ":") - 1) & listing
2747     updated = Replace(updated, Quote("status") & ":" & Quote("ok"), Quote("status") & ":" & Quote("failed"))
2748     updated = Replace(updated, Quote("error") & ":" & Quote(""), Quote("error") & ":" & Quote("kept in place, not zipped: could not move to the -private folder (" & reason & ")"))
2749     resultRows = Replace(resultRows, prefix, updated)
2750     tail = NameCleanupFailed(fs, folder, listing, leafRx)
2751     If Len(tail) = 0 Then tail = "private move failed"
2752     If Len(tail) > 0 Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & tail
2753     Err.Clear
2754     Resume NameNextRow
End Sub

Private Function NameCleanupFailed(ByVal fs As Object, ByVal folder As String, ByVal listing As String, ByVal leafRx As Object) As String
    Dim leaf As Object, key As String, failed As String
2759     On Error Resume Next
2760     For Each leaf In leafRx.Execute(listing)
2761         key = CStr(leaf.SubMatches(0))
2762         If fs.FileExists(fs.BuildPath(folder, key)) Then failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2763         If Err.Number <> 0 Then
2764             failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2765             Err.Clear
        End If
    Next leaf
2768     NameCleanupFailed = failed
End Function

Private Function PdfBigEndianHit(ByVal data As String, ByVal word As String, ByVal wholeWord As Boolean) As Boolean
    ' Swap only the short needle, not millions of file bytes; the zero byte belongs to the preceding BE character.
    Dim little As String, needle As String, i As Long, pos As Long, before As String, after As String
2774     little = BytesAsLatin1(word, "unicode")
2775     For i = 1 To Len(little) - 1 Step 2
2776         needle = needle & Mid$(little, i + 1, 1) & Mid$(little, i, 1)
    Next i
2778     needle = AsciiLower(needle)
2779     If Len(needle) = 0 Then Exit Function
2780     pos = InStr(1, data, needle, vbBinaryCompare)
2781     Do While pos > 0
2782         before = ""
2783         after = ""
2784         If pos > 2 Then
2785             If Mid$(data, pos - 2, 1) = ChrW(0) Then before = Mid$(data, pos - 1, 1)
        End If
2787         If pos + Len(needle) < Len(data) Then
2788             If Mid$(data, pos + Len(needle), 1) = ChrW(0) Then after = Mid$(data, pos + Len(needle) + 1, 1)
        End If
2790         If wholeWord Then
2791             If Not IsAsciiAlnum(before) And Not IsAsciiAlnum(after) Then PdfBigEndianHit = True: Exit Function
        Else
2793             If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then PdfBigEndianHit = True: Exit Function
        End If
2795         pos = InStr(pos + 1, data, needle, vbBinaryCompare)
    Loop
End Function

Private Function PdfKind(ByVal data As String) As String
    Dim words As Variant, kinds As Variant, k As Long, word As String, f As Variant, scan As String
2801     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2802     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2803     scan = AsciiLower(data)
2804     For k = 0 To 4
2805         word = CStr(words(k))
2806         If Len(word) > 0 Then
2807             For Each f In Array(word, LCase$(word), UCase$(word))
2808                 If NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "utf-8")), False, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "unicode")), True, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(AnsiAsLatin1(CStr(f))), False, NameInsideComponents(LCase$(word))) Or PdfBigEndianHit(scan, CStr(f), NameInsideComponents(LCase$(word))) Then
2809                     If InStr(PdfKind, CStr(kinds(k))) = 0 Then PdfKind = PdfKind & IIf(Len(PdfKind) > 0, " / ", "") & CStr(kinds(k))
2810                     Exit For
                End If
            Next f
        End If
    Next k
End Function

Private Function PdfDecoded(ByVal value As String) As String
    Dim i As Long, c As String, result As String, digits As String, code As Long, k As Long
2819     i = 2
2820     Do While i < Len(value)
2821         c = Mid$(value, i, 1)
2822         If Left$(value, 1) = "<" Then
2823             If InStr("0123456789abcdefABCDEF", c) > 0 Then digits = digits & c
        ElseIf c = "\" Then
2825             i = i + 1
2826             c = Mid$(value, i, 1)
2827             If c >= "0" And c <= "7" Then
2828                 code = 0
2829                 k = 0
2830                 Do While i < Len(value) And k < 3
2831                     c = Mid$(value, i, 1)
2832                     If c < "0" Or c > "7" Then Exit Do
2833                     code = code * 8 + CLng(c)
2834                     i = i + 1
2835                     k = k + 1
                Loop
2837                 result = result & ChrW(code And 255)
2838                 i = i - 1
            Else
2840                 If c = vbCr Or c = vbLf Then
2841                     If c = vbCr And Mid$(value, i + 1, 1) = vbLf Then i = i + 1
                Else
2843                     If c = "n" Then c = vbLf
2844                     If c = "r" Then c = vbCr
2845                     If c = "t" Then c = vbTab
2846                     If c = "b" Then c = ChrW(8)
2847                     If c = "f" Then c = ChrW(12)
2848                     result = result & c
                End If
            End If
        Else
2852             result = result & c
        End If
2854         i = i + 1
    Loop
2856     If Left$(value, 1) = "<" Then
2857         If Len(digits) Mod 2 = 1 Then digits = digits & "0"
2858         For i = 1 To Len(digits) Step 2
2859             result = result & ChrW(CLng("&H" & Mid$(digits, i, 2)))
        Next i
    End If
2862     If Left$(result, 2) = ChrW(254) & ChrW(255) Then
2863         digits = ""
2864         For i = 3 To Len(result) - 1 Step 2
2865             digits = digits & Mid$(result, i + 1, 1) & Mid$(result, i, 1)
        Next i
2867         result = digits
    End If
2869     PdfDecoded = result
End Function

Private Function PdfInStream(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, finish As Long
2874     start = InStrRev(Left$(data, pos), "stream" & vbLf)
2875     If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
2876     Do While start > 1
2877         If Not IsAsciiAlnum(Mid$(data, start - 1, 1)) Then Exit Do
2878         finish = start - 1
2879         start = InStrRev(Left$(data, finish), "stream" & vbLf)
2880         If start = 0 Then start = InStrRev(Left$(data, finish), "stream" & vbCr)
    Loop
2882     If start > 0 Then
2883         finish = InStr(start, data, "endstream")
2884         PdfInStream = (finish = 0 Or pos < finish)
    End If
End Function

Private Function PdfPlan(ByVal data As String, ByRef cleaned As String, ByRef unsafe As Boolean) As String
    Dim outside As String
    Dim regex As Object, found As Object, item As Object, value As String, kind As String, where As String, notes As String, pos As Long, replacement As String, field As String, node As Object, nodes As Object, packet As Object, packets As Object
2891     cleaned = data
2892     unsafe = False
2893     Set regex = CreateObject("VBScript.RegExp")
2894     regex.Global = True
2895     regex.Pattern = "(/([A-Za-z0-9]+)\s*)?(\((\\[\s\S]|[^()\\])*\)|<([0-9a-fA-F\s]*)>)"
2896     Set found = regex.Execute(data)
2897     For Each item In found
2898         value = CStr(item.SubMatches(2))
2899         kind = PdfKind(PdfDecoded(value))
2900         If Len(kind) > 0 Then
2901             where = "/" & CStr(item.SubMatches(1))
2902             If InStr("|Author|Title|Creator|Producer|Subject|Keywords|", "|" & CStr(item.SubMatches(1)) & "|") = 0 Or Len(CStr(item.SubMatches(1))) = 0 Then where = "elsewhere": unsafe = True
2903             If InStrRev(Left$(data, item.FirstIndex), "<<") <= InStrRev(Left$(data, item.FirstIndex), ">>") Then where = "elsewhere": unsafe = True
2904             pos = item.FirstIndex + Len(item.Value) - Len(value) + 1
2905             If PdfInStream(data, pos) Then where = "inside a content stream": unsafe = True
2906             If Len(notes) > 0 Then notes = notes & "; "
2907             notes = notes & where & " held " & kind
2908             If where <> "inside a content stream" And where <> "elsewhere" Then
2909                 replacement = "(" & String$(Len(value) - 2, "x") & ")"
2910                 If Left$(value, 1) = "<" Then replacement = "<" & String$(Len(value) - 2, "0") & ">"
2911                 Mid$(cleaned, pos, Len(value)) = replacement
            End If
        End If
    Next item
2915     regex.Pattern = "<(x:xmpmeta|xmpmeta)\b[\s\S]*?</(x:xmpmeta|xmpmeta)>"
2916     Set packets = regex.Execute(data)
2917     For Each packet In packets
2918         regex.Pattern = "<[^>]*>|[^<]+"
2919         Set nodes = regex.Execute(packet.Value)
2920         field = "elsewhere"
2921         For Each node In nodes
2922             value = node.Value
2923             If Left$(value, 1) = "<" Then
2924                 For Each item In Array("dc:creator", "xmp:CreatorTool", "pdf:Producer", "dc:title", "dc:description", "pdf:Keywords")
2925                     If Left$(value, Len(CStr(item)) + 1) = "<" & CStr(item) Then field = CStr(item)
2926                     If Left$(value, Len(CStr(item)) + 2) = "</" & CStr(item) Then field = "elsewhere"
                Next item
            Else
2929                 kind = PdfKind(value)
2930                 If Len(kind) > 0 Then
2931                     pos = packet.FirstIndex + node.FirstIndex + 1
2932                     where = field
2933                     If PdfInStream(data, pos) Then where = "inside a content stream"
2934                     If Len(notes) > 0 Then notes = notes & "; "
2935                     notes = notes & where & " held " & kind
2936                     If where = "elsewhere" Or where = "inside a content stream" Then
2937                         unsafe = True
                    Else
2939                         Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")
                    End If
                End If
            End If
        Next node
    Next packet
2945     outside = cleaned
2946     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
2947     For Each item In regex.Execute(cleaned)
2948         kind = PdfKind(item.Value)
2949         If Len(kind) > 0 Then
2950             If Len(notes) > 0 Then notes = notes & "; "
2951             notes = notes & "inside a content stream held " & kind
2952             unsafe = True
        End If
2954         Mid$(outside, item.FirstIndex + 1, Len(item.Value)) = String$(Len(item.Value), ChrW(0))
    Next item
2956     kind = PdfKind(outside)
2957     If Len(kind) > 0 Then
2958         If Len(notes) > 0 Then notes = notes & "; "
2959         notes = notes & "elsewhere held " & kind
2960         unsafe = True
    End If
2962     PdfPlan = notes
End Function

Private Sub PdfWrite(ByVal path As String, ByVal data As String)
    Dim stream As Object
2967     Set stream = CreateObject("ADODB.Stream")
2968     stream.Type = 2
2969     stream.Charset = "iso-8859-1"
2970     stream.Open
2971     stream.WriteText data
2972     stream.SaveToFile path, 2
2973     stream.Close
End Sub

Private Function PdfStreams(ByVal path As String, ByVal data As String) As String
    Dim fs As Object, tempDir As String, scanFile As String, scriptPath As String, script As String, command As String
    Dim code As Long, decoded As String, cleaned As String, notes As String, kind As String, unsafe As Boolean, where As String, label As Variant, scanPass As Long, scanPath As String
    Dim failureNumber As Long, failureText As String
2980     On Error GoTo Failed
2981     Set fs = CreateObject("Scripting.FileSystemObject")
2982     tempDir = fs.BuildPath(fs.GetSpecialFolder(2), "FixtureScan-" & fs.GetTempName)
2983     If Len(currentFolder) > 0 Then
2984         If LCase$(Left$(fs.GetAbsolutePathName(tempDir), Len(fs.GetAbsolutePathName(currentFolder)) + 1)) = LCase$(fs.GetAbsolutePathName(currentFolder) & "\") Then Err.Raise 5, , "scan temp must be outside the output folder"
    End If
2986     fs.CreateFolder tempDir
2987     scanTempDir = tempDir
2988     scanFile = fs.BuildPath(tempDir, "FixtureScan-decoded.bin")
2989     scriptPath = fs.BuildPath(tempDir, "scan.ps1")
2990     script = script & "param([string]$pdf,[string]$output)" & vbCrLf
2991     script = script & "$ErrorActionPreference='Stop'" & vbCrLf
2992     script = script & "try {" & vbCrLf
2993     script = script & " $bytes=[IO.File]::ReadAllBytes($pdf); $enc=[Text.Encoding]::GetEncoding(28591); $text=$enc.GetString($bytes)" & vbCrLf
2994     script = script & " $sink=New-Object IO.MemoryStream; $metadataSink=New-Object IO.MemoryStream" & vbCrLf
2995     script = script & " foreach($m in [regex]::Matches($text,'\bstream(?:\r\n|\r|\n)')) {" & vbCrLf
2996     script = script & "  $prefix=$text.Substring(0,$m.Index).TrimEnd(); if(!$prefix.EndsWith('>>')) { throw 'dictionary' }" & vbCrLf
2997     script = script & "  $depth=1; $i=$prefix.Length-2" & vbCrLf
2998     script = script & "  while($i -gt 0 -and $depth -gt 0) { $i--; $pair=$prefix.Substring([Math]::Max(0,$i-1),2); if($pair -eq '>>'){$depth++;$i--} elseif($pair -eq '<<'){$depth--;$i--} }" & vbCrLf
2999     script = script & "  if($depth -ne 0){throw 'dictionary'}; $dict=$prefix.Substring($i)" & vbCrLf
3000     script = script & "  $len=[regex]::Match($dict,'/Length\s+(\d+)\b(?!\s+\d+\s+R)'); if(!$len.Success){throw 'length'}" & vbCrLf
3001     script = script & "  $start=$m.Index+$m.Length; $size=[int]$len.Groups[1].Value; $end=$text.IndexOf('endstream',$start)" & vbCrLf
3002     script = script & "  if($end -lt ($start+$size)){throw 'length'}; if($text.Substring($start+$size,$end-$start-$size) -notmatch '^(\r\n|\r|\n)?$'){throw 'length'}" & vbCrLf
3003     script = script & "  if($dict -notmatch '/Filter\b'){continue}" & vbCrLf
3004     script = script & "  if($dict -notmatch '/Filter\s*/FlateDecode\b'){throw 'filter'}" & vbCrLf
3005     script = script & "  $pred=[regex]::Match($dict,'/Predictor\s+(\d+)'); if($pred.Success -and [int]$pred.Groups[1].Value -ge 2){throw 'predictor'}" & vbCrLf
3006     script = script & "  if($size -lt 8){throw 'inflate'}" & vbCrLf
3007     script = script & "  $cmf=[int]$bytes[$start]; $flg=[int]$bytes[$start+1]" & vbCrLf
3008     script = script & "  if(($cmf -band 15) -ne 8 -or ($cmf -shr 4) -gt 7 -or (($cmf*256+$flg)%31) -ne 0 -or ($flg -band 32) -ne 0){throw 'zlib'}" & vbCrLf
3009     script = script & "  $input=New-Object IO.MemoryStream(,$bytes[($start+2)..($start+$size-5)])" & vbCrLf
3010     script = script & "  $deflate=New-Object IO.Compression.DeflateStream($input,[IO.Compression.CompressionMode]::Decompress)" & vbCrLf
3011     script = script & "  $decoded=New-Object IO.MemoryStream; $buffer=New-Object byte[] 8192" & vbCrLf
3012     script = script & "  try { while(($n=$deflate.Read($buffer,0,$buffer.Length)) -gt 0){$decoded.Write($buffer,0,$n); if($decoded.Length -gt 4194304){throw 'size'}} } finally {$deflate.Dispose();$input.Dispose()}" & vbCrLf
3013     script = script & "  $raw=$decoded.ToArray(); $decoded.Dispose()" & vbCrLf
3014     script = script & "  [long]$a=1; [long]$b=0; foreach($v in $raw){$a=($a+$v)%65521;$b=($b+$a)%65521}" & vbCrLf
3015     script = script & "  [long]$check=($b*65536+$a); [long]$expected=0; for($j=$start+$size-4;$j -lt $start+$size;$j++){$expected=$expected*256+$bytes[$j]}" & vbCrLf
3016     script = script & "  if($check -ne $expected){throw 'checksum'}" & vbCrLf
3017     script = script & "  $destination=$sink; if($dict -match '/Type\s*/Metadata\b'){$destination=$metadataSink}; $destination.Write($raw,0,$raw.Length); $destination.WriteByte(10); if(($sink.Length+$metadataSink.Length) -gt 4194304){throw 'size'}" & vbCrLf
3018     script = script & " }" & vbCrLf
3019     script = script & " [IO.File]::WriteAllBytes($output,$sink.ToArray()); $sink.Dispose(); [IO.File]::WriteAllBytes($output+'.metadata',$metadataSink.ToArray()); $metadataSink.Dispose()" & vbCrLf
3020     script = script & " [IO.File]::WriteAllText($output+'.status','ok'); exit 0" & vbCrLf
3021     script = script & "} catch { [IO.File]::WriteAllText($output+'.status','held:unreadable'); exit 1 }" & vbCrLf
3022     WriteUtf8 scriptPath, script
    ' Outer PowerShell waits for the hidden helper, checks its exit code, and kills it after 60 s.
3024     command = "$p=Start-Process powershell.exe -WindowStyle Hidden -PassThru -ArgumentList '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File """ & Replace(scriptPath, "'", "''") & """ -pdf """ & Replace(path, "'", "''") & """ -output """ & Replace(scanFile, "'", "''") & """'; if(!$p.WaitForExit(60000)){$p.Kill();exit 1};exit $p.ExitCode"
3025     WriteUtf8 fs.BuildPath(tempDir, "launch.ps1"), command
3026     code = CreateObject("WScript.Shell").Run("powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File " & Chr$(34) & fs.BuildPath(tempDir, "launch.ps1") & Chr$(34), 0, True)
3027     If code <> 0 Then GoTo Held
3028     If Not fs.FileExists(scanFile & ".status") Then GoTo Held
3029     If Trim$(ReadLatin1(scanFile & ".status", 256)) <> "ok" Then GoTo Held
3030     For scanPass = 0 To 1
3031         scanPath = scanFile
3032         where = "inside a content stream"
3033         If scanPass = 1 Then
3034             scanPath = scanFile & ".metadata"
3035             where = "in compressed metadata"
        End If
3037         decoded = ReadLatin1(scanPath, 4194304)
3038         notes = PdfPlan(decoded, cleaned, unsafe)
3039         kind = PdfKind(decoded)
3040         If Len(notes) > 0 Or Len(kind) > 0 Then
3041             If Len(kind) = 0 Then
3042                 For Each label In Array("user name", "profile folder", "computer name", "domain", "logon server")
3043                     If InStr(notes, CStr(label)) > 0 Then kind = kind & IIf(Len(kind) > 0, " / ", "") & CStr(label)
                Next label
3045                 If Len(kind) = 0 Then kind = "an unknown name kind"
            End If
3047             PdfStreams = where & " held " & kind
3048             Exit For
        End If
    Next scanPass
ScanCleanup:
3052     On Error Resume Next
3053     Set fs = CreateObject("Scripting.FileSystemObject")
3054     If Len(tempDir) > 0 Then
3055         If fs.FolderExists(tempDir) Then fs.DeleteFolder tempDir, True
    End If
3057     If Err.Number <> 0 Then
3058         PdfStreams = "a compressed part it could not read held an unknown name kind"
3059         Err.Clear
    Else
3061         scanTempDir = ""
    End If
3063     On Error GoTo 0
3064     If failureNumber <> 0 Then Err.Raise failureNumber, "PdfStreams", failureText
3065     Exit Function
Held:
3067     PdfStreams = "a compressed part it could not read held an unknown name kind"
3068     GoTo ScanCleanup
Failed:
3070     failureNumber = Err.Number: failureText = Err.Description
3071     Resume ScanCleanup
End Function

Private Function PdfGuard(ByVal path As String) As String
    Dim data As String, cleaned As String, again As String, notes As String, remaining As String, unsafe As Boolean
3076     stepLabel = currentIdentity & ": pdf privacy check"
3077     On Error GoTo Failed
3078     data = ReadLatin1(path, 4194304)
3079     notes = PdfStreams(path, data)
3080     If Len(notes) > 0 Then PdfGuard = notes: Exit Function
3081     notes = PdfPlan(data, cleaned, unsafe)
3082     If Len(notes) = 0 Then Exit Function
3083     If unsafe Then PdfGuard = notes: Exit Function
3084     PdfWrite path, cleaned
3085     data = ReadLatin1(path, 4194304)
3086     If data <> cleaned Then PdfGuard = notes & "; write/read verification failed": Exit Function
3087     remaining = PdfStreams(path, data)
3088     If Len(remaining) > 0 Then PdfGuard = remaining: Exit Function
3089     remaining = PdfPlan(data, again, unsafe)
3090     If Len(remaining) > 0 Then PdfGuard = notes & "; re-check found a hit": Exit Function
3091     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & notes & "; replaced in place, re-checked clean"
3092     RecordMitigation "pdf-metadata-scrubbed", False, True
3093     Exit Function
Failed:
3095     If Len(notes) = 0 Then notes = "elsewhere held an unknown name kind"
3096     Err.Clear
3097     PdfGuard = notes & "; could not be checked or scrubbed"
End Function

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
3103     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
3105     value = CStr(doc.SummaryInfo(field))
3106     If Err.Number <> 0 Then
3107         Err.Clear
3108         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
3110         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
3112         result = NEUTRAL_VALUE
    Else
3114         result = "set by SolidWorks (redacted)"
    End If
3116     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
3121     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
3127     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
3132     For field = 2 To 5
3133         status = SummaryStatus(field)
3134         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
3140     labels = Array("author", "keywords", "comment", "savedby")
3141     For field = 2 To 5
3142         status = rbStatus(field)
3143         If Len(status) = 0 Then status = "not read"
3144         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
3146     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
3152     If launched Then
3153         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
3155         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
3157         note = "user name notice: shown, answer OK"
    End If
3159     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
3164     Set stream = CreateObject("ADODB.Stream")
3165     stream.Type = 2
3166     stream.Charset = charset
3167     stream.Open
3168     stream.LoadFromFile path
3169     text = stream.ReadText
3170     stream.Close
3171     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
3177     Set stream = CreateObject("ADODB.Stream")
3178     stream.Type = 2
3179     stream.Charset = "utf-8"
3180     stream.Open
3181     stream.WriteText text
3182     stream.Position = 0
3183     stream.Type = 1
3184     stream.Position = 3
3185     again = stream.Read
3186     stream.Close
3187     same = (UBound(again) = UBound(bytes))
3188     If same Then
3189         For i = 0 To UBound(bytes)
3190             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
3193     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
3201     Set stream = CreateObject("ADODB.Stream")
3202     stream.Type = 1
3203     stream.Open
3204     stream.LoadFromFile path
3205     size = stream.Size
3206     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
3207     If size = 0 Then
3208         stream.Close
3209         sweepEncoding = "utf-8"
3210         SweepRead = ""
3211         Exit Function
    End If
3213     bytes = stream.Read
3214     stream.Close
3215     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
3216         sweepEncoding = "utf-16-le-bom"
3217         SweepRead = SweepText(path, "unicode")
3218         Exit Function
    End If
3220     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
3221         sweepEncoding = "utf-16-be-bom"
3222         SweepRead = SweepText(path, "unicodeFFFE")
3223         Exit Function
    End If
3225     If size >= 3 Then
3226         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
3227             sweepEncoding = "utf-8-bom"
3228             SweepRead = SweepText(path, "utf-8")
3229             Exit Function
        End If
    End If
3232     For i = 0 To UBound(bytes)
3233         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
3235     text = SweepText(path, "utf-8")
3236     If SweepReencodes(text, bytes) Then
3237         sweepEncoding = "utf-8"
3238         SweepRead = text
3239         Exit Function
    End If
3241     sweepEncoding = "ansi"
3242     channel = FreeFile
3243     Open path For Binary Access Read As #channel
3244     text = Space$(LOF(channel))
3245     Get #channel, , text
3246     Close #channel
3247     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
3253     Select Case sweepEncoding
        Case "utf-8"
3255             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
3257             Set stream = CreateObject("ADODB.Stream")
3258             stream.Type = 2
3259             If sweepEncoding = "utf-16-le-bom" Then
3260                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
3262                 stream.Charset = "unicodeFFFE"
            Else
3264                 stream.Charset = "utf-8"
            End If
3266             stream.Open
3267             stream.WriteText text
3268             stream.SaveToFile path, 2
3269             stream.Close
        Case Else
3271             Set fs = CreateObject("Scripting.FileSystemObject")
3272             If fs.FileExists(path) Then fs.DeleteFile path, True
3273             channel = FreeFile
3274             Open path For Binary Access Write As #channel
3275             Put #channel, , text
3276             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
3283     Set stream = CreateObject("ADODB.Stream")
3284     stream.Type = 2
3285     stream.Charset = "iso-8859-1"
3286     stream.Open
3287     stream.LoadFromFile path
3288     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
3289     text = stream.ReadText
3290     stream.Close
3291     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
3297     Set stream = CreateObject("ADODB.Stream")
3298     stream.Type = 2
3299     stream.Charset = charset
3300     stream.Open
3301     stream.WriteText text
3302     stream.Position = 0
3303     stream.Type = 1
3304     If charset = "utf-8" Then skip = 3
3305     If charset = "unicode" Then skip = 2
3306     stream.Position = skip
3307     If stream.Size > skip Then
3308         bytes = stream.Read
3309         For i = 0 To UBound(bytes)
3310             result = result & ChrW(bytes(i))
        Next i
    End If
3313     stream.Close
3314     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
3320     ok = True
3321     For i = 1 To Len(text)
3322         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
3324     If ok Then
3325         For i = 1 To Len(text)
3326             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
3329     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
3335     For code = 65 To 90
3336         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
3338     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
3346     unit = 1
3347     If wide Then unit = 2
3348     If Len(needle) > 0 Then
3349         pos = InStr(1, data, needle, vbBinaryCompare)
3350         Do While pos > 0 And Not found
3351             before = ""
3352             after = ""
3353             If pos > unit Then before = Mid$(data, pos - unit, 1)
3354             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
3355             If word Then
3356                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
3358                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
3360             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
3363     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
3371     data = AsciiLower(ReadLatin1(path, 4194304))
3372     words(0) = EnvText("USERNAME")
3373     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
3374     words(2) = EnvText("COMPUTERNAME")
3375     words(3) = EnvText("USERDOMAIN")
3376     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
3377     For k = 0 To 4
3378         word = words(k)
3379         If Len(word) > 0 Then
3380             isWord = NameInsideComponents(LCase$(word))
3381             forms(0) = word
3382             forms(1) = LCase$(word)
3383             forms(2) = UCase$(word)
3384             For f = 0 To 2
3385                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
3386                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
3387                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
3388                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
3390                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
3395     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3400     For attempt = 1 To 3
3401         If Not done Then
3402             On Error Resume Next
3403             Err.Clear
3404             If fs.FileExists(path) Then fs.DeleteFile path, True
3405             done = (Err.Number = 0 And Not fs.FileExists(path))
3406             Err.Clear
3407             On Error GoTo 0
        End If
    Next attempt
3410     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3415     For attempt = 1 To 3
3416         If Not done Then
3417             On Error Resume Next
3418             Err.Clear
3419             fs.CreateTextFile(path, True).Close
3420             done = (Err.Number = 0)
3421             Err.Clear
3422             On Error GoTo 0
        End If
    Next attempt
3425     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
3429     If Len(notes) > 0 Then notes = notes & " | "
3430     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
3439     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
3440     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
3441     why = "stray file, name found"
3442     On Error Resume Next
3443     hit = StrayHasNeedle(path)
3444     If Err.Number <> 0 Then
3445         hit = True
3446         why = "stray file, unreadable"
3447         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
3449     Err.Clear
3450     On Error GoTo 0
3451     If Not hit Then Exit Sub
3452     If SweepDelete(fs, path) Then
3453         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
3455         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
3457         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3458         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
3466     fileName = fs.GetFileName(path)
3467     ext = LCase$(fs.GetExtensionName(path))
3468     If LCase$(Left$(fileName, 12)) = "fixturescan-" Then
3469         privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
3470         SweepNote notes, "zip refused: scan temp in output folder"
3471         Exit Sub
    End If
3473     If InStr(", " & privateStuck & ", ", ", " & fileName & ", ") > 0 Then Exit Sub
3474     If ext = "pdf" Then
3475         If Not nameHolds Is Nothing Then
3476             If nameHolds.Exists(fileName) Then
3477                 If Not namesAllowed Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
3478                 Exit Sub
            End If
        End If
    End If
3482     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
3483         If Not SweepDelete(fs, path) Then
3484             If SweepTruncate(fs, path) Then
3485                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
3487                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
3490         Exit Sub
    End If
3492     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
3493         SweepStray fs, path, fileName, ext, notes
3494         Exit Sub
    End If
3496     For attempt = 1 To 3
3497         If Not done Then
3498             On Error Resume Next
3499             Err.Clear
3500             text = SweepRead(path)
3501             If Err.Number = 0 Then
3502                 cleaned = PrivacyScrub(text)
3503                 If cleaned <> text Then SweepWrite path, cleaned
            End If
3505             done = (Err.Number = 0)
3506             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
3507             Err.Clear
3508             On Error GoTo 0
        End If
    Next attempt
3511     If done Then Exit Sub
3512     reason = "unreadable"
3513     If capped Then reason = "too large to check (over 4 MB)"
3514     sweepEmptiedCount = sweepEmptiedCount + 1
3515     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
3516     sweepEmptied = sweepEmptied & fileName
3517     If SweepTruncate(fs, path) Then
3518         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
3520         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
3522         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3523         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
3529     sweepListFailed = True
3530     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
3531     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
3536     On Error Resume Next
3537     Err.Clear
3538     Set here = fs.GetFolder(dirPath)
3539     If Err.Number = 0 Then Set children = here.Files
3540     If Err.Number = 0 Then
3541         For Each item In children
3542             list = list & item.Path & vbLf
        Next item
    End If
3545     If Err.Number <> 0 Then SweepListFailure dirPath, notes
3546     entries = Split(list, vbLf)
3547     For i = 0 To UBound(entries)
3548         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
3550     list = ""
3551     If Not here Is Nothing Then Set children = here.SubFolders
3552     If Err.Number = 0 And Not here Is Nothing Then
3553         For Each item In children
3554             list = list & item.Path & vbLf
        Next item
    End If
3557     If Err.Number <> 0 Then SweepListFailure dirPath, notes
3558     entries = Split(list, vbLf)
3559     For i = 0 To UBound(entries)
3560         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
3567     Set fs = CreateObject("Scripting.FileSystemObject")
3568     SweepFolder fs, folder, notes
3569     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
3570     If sweepAnsiSkipped Then
3571         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
3572         sweepAnsiSkipped = False
    End If
3574     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3582     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3584     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3586     doc.SummaryInfo(4) = ""
3587     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3589     doc.SummaryInfo(5) = NEUTRAL_VALUE
3590     Err.Clear
3591     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
3593     Set manager = doc.Extension.CustomPropertyManager("")
3594     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
3596         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
3598         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
3601     configs = doc.GetConfigurationNames()
3602     If Not IsEmpty(configs) Then
3603         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
3605             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
3606             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
3608                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
3610                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
3618     text = Replace(text, "\", "\\")
3619     text = Replace(text, Chr$(34), "\" & Chr$(34))
3620     text = Replace(text, vbCr, "\r")
3621     text = Replace(text, vbLf, "\n")
3622     text = Replace(text, vbTab, "\t")
3623     For code = 0 To 31
3624         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
3626     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
3631     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
3632     Set regex = CreateObject("VBScript.RegExp")
3633     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
3637     text = PrivacyScrub(text)
3638     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
3639     text = regex.Replace(text, "<path>")
3640     regex.Pattern = "\\\\[^\s""']+"
3641     text = regex.Replace(text, "<path>")
3642     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
3643     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
3648     Set stream = CreateObject("ADODB.Stream")
3649     stream.Type = 2
3650     stream.Charset = "utf-8"
3651     stream.Open
3652     stream.WriteText text
3653     stream.Position = 0
3654     stream.Type = 1
3655     stream.Position = 3
3656     Set binaryStream = CreateObject("ADODB.Stream")
3657     binaryStream.Type = 1
3658     binaryStream.Open
3659     stream.CopyTo binaryStream
3660     binaryStream.SaveToFile path, 2
3661     binaryStream.Close
3662     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
3668     If Not replayingPicks Then RememberPick entity, appendSelection, mark
3669     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
3671     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
3673     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
3676     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
3678     If TypeOf entity Is SldWorks.SketchSegment Then
3679         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
3681         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
3683         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
3687         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3688         selected = TryTopologySelect(topology, appendSelection, data)
3689         afterSelect = before
3690         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
3692             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
3693             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
3694             If Select4Grew(appendSelection, before, afterSelect) Then
3695                 RecordMitigation "select4-false-but-selected", True
3696                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
3697                 selected = True
            End If
        End If
3700         If Not selected Then
3701             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
3703             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
3704                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
3706             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
3713     If Not appendSelection Then pickCount = 0
3714     If pickCount < 0 Then Exit Sub
3715     If pickCount > 3 Then
3716         pickCount = -1
3717         Exit Sub
    End If
3719     Set pickEntities(pickCount) = entity
3720     pickAppends(pickCount) = appendSelection
3721     pickMarks(pickCount) = mark
3722     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
3728     If appendSelection Then
3729         Select4Grew = (after = before + 1)
    Else
3731         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
3740     If Not appendSelection Then Exit Function
3741     RecordMitigation "multiselect2-append-count", True
3742     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3743     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3744     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3745     If after <> before + 1 Then Exit Function
3746     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
3747     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
3753     If Not IsArray(matrix) Then Exit Function
3754     first = LBound(matrix)
3755     If UBound(matrix) - first < 12 Then Exit Function
3756     For i = 0 To 12
3757         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
3759     For i = 0 To 2
3760         For j = 0 To 2
3761             dot = 0#
3762             For k = 0 To 2
3763                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
3765             expected = 0#
3766             If i = j Then expected = 1#
3767             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
3770     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
3776     first = LBound(matrix)
3777     scaleFactor = CDbl(matrix(first + 12))
3778     For j = 0 To 2
3779         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
3781     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
3786     For i = LBound(values) To UBound(values)
3787         If i > LBound(values) Then text = text & ","
3788         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
3790     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
3794     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
3804     matrix = view.ModelToViewTransform.ArrayData
3805     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
3806     first = LBound(matrix)
3807     For i = 0 To 5
3808         ones = 0
3809         zeros = 0
3810         For j = 0 To 2
3811             If i < 3 Then
3812                 value = CDbl(matrix(first + 3 * i + j))
            Else
3814                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
3816             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
3817             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
3819         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
3821     For i = 0 To 2
3822         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
3829     first = LBound(matrix)
3830     For j = 0 To 2
3831         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
3833     For i = 0 To 2
3834         For j = 0 To 2
3835             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3838     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
3844     first = LBound(matrix)
3845     For i = 0 To 2
3846         For j = 0 To 2
3847             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3850     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
3854     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3862     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3867     For i = 0 To 2
3868         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3870     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3876     stored = record(key)
3877     If convert = 0 Then
3878         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3880         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
3887     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
3889         Set curve = entity.GetCurve()
3890         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
3892             If curve.IsLine() Then
3893                 Set record = CreateObject("Scripting.Dictionary")
3894                 record("kind") = "line"
3895                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
3897                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
3899                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
3901                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
3904                 parameters = curve.CircleParams
3905                 Set record = CreateObject("Scripting.Dictionary")
3906                 record("kind") = "circle"
3907                 Set record("entity") = entity
3908                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
3910                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
3911                 record("radius") = CDbl(parameters(6))
3912                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
3914                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function ShiftPoint(ByVal point As Variant, ByVal shift As Variant) As Variant
3921     ShiftPoint = Array(CDbl(point(0)) + CDbl(shift(0)), CDbl(point(1)) + CDbl(shift(1)), CDbl(point(2)) + CDbl(shift(2)))
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal shift As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once moved by `shift`?
    Dim record As Object
3927     For Each record In mine
3928         If Not InsideBox(ShiftPoint(record("p0"), shift), box(1), box(2)) Then Exit Function
3929         If record("kind") = "line" Then
3930             If Not InsideBox(ShiftPoint(record("p1"), shift), box(1), box(2)) Then Exit Function
        End If
    Next record
3933     ComponentFits = True
End Function

Private Function AssemblyOwnPrefix(ByVal prefix As String, ByVal own As String) As Boolean
    Dim tail As String, i As Long
3938     If Len(own) = 0 Then Exit Function
3939     If StrComp(prefix, own, vbTextCompare) = 0 Then AssemblyOwnPrefix = True: Exit Function
3940     If StrComp(Left$(prefix, Len(own) + 1), own & "-", vbTextCompare) <> 0 Then Exit Function
3941     tail = Mid$(prefix, Len(own) + 2)
3942     If Len(tail) = 0 Then Exit Function
3943     For i = 1 To Len(tail)
3944         If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Exit Function
    Next i
3946     AssemblyOwnPrefix = True
End Function

Private Sub AddAssemblyEdges(ByVal view As Object, ByVal components As Variant, ByVal found As Collection, ByVal assemblyName As String)
    ' The drawing view of an assembly (D19a): IView.GetVisibleEntities2 takes the component whose edges are wanted (Nothing gives a part's), so each component
    ' the view shows is asked in turn (IView.GetVisibleComponents). components(k) = Array(name, low, high, shift) in meters: the component's box in the assembly
    ' and where its own origin stands there. The reported points are taken as assembly coordinates when they all lie in that box, else as the part's own
    ' coordinates moved by the shift (mitigation drawing-assembly-edges-part-space); when neither fits, the recipe fails naming the component.
    Dim shown As Variant, component As Variant, label As String, k As Long, which As Long, raw As Variant, mine As Collection, record As Object
    Dim shift As Variant, seen As String, viewName As String, moved As Boolean, box As Variant, size As Long, shownNames As String, shownCount As Long
    stepLabel = currentIdentity & ": AddAssemblyEdges GetName2"
3957     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
3959     shown = view.GetVisibleComponents()
3960     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
3962     For Each component In shown
3963         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
3965         shownNames = shownNames & CStr(component.Name2)
3966         shownCount = shownCount + 1
    Next component
3968     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
3969     seen = ","
3970     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
3972         label = CStr(component.Name2)
3973         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
        ' Only a prefix that is exactly the assembly's own name is removed: a component under any other prefix (sub-1/pin-1) is not top-level and never matches.
3975         If InStr(label, "/") > 0 Then
3976             If AssemblyOwnPrefix(Left$(label, InStr(label, "/") - 1), assemblyName) And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)
        End If
3978         size = Len(label)
3979         Do While size > 0
3980             If Mid$(label, size, 1) Like "#" Then
3981                 size = size - 1
            Else
3983                 Exit Do
            End If
        Loop
3986         If size > 0 And size < Len(label) Then
3987             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
3989         which = -1
3990         For k = 0 To UBound(components)
3991             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
3993         If which >= 0 Then
3994             box = components(which)
3995             label = CStr(components(which)(0))
3996             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
3998             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
3999             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
4000             Set mine = New Collection
4001             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
4003             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
4004             shift = Array(0#, 0#, 0#)
4005             moved = False
4006             If Not ComponentFits(mine, box, shift) Then
4007                 shift = box(3)
4008                 moved = True
4009                 If Not ComponentFits(mine, box, shift) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
4011             If moved Then
4012                 RecordMitigation "drawing-assembly-edges-part-space", True, True
4013                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
4015             For Each record In mine
4016                 record("p0") = ShiftPoint(record("p0"), shift)
4017                 If record("kind") = "line" Then record("p1") = ShiftPoint(record("p1"), shift)
4018                 If record("kind") = "circle" Then record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(record("raw")(3)), CDbl(record("raw")(4)), CDbl(record("raw")(5)), CDbl(record("raw")(6)))
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
4020                 found.Add record
            Next record
        End If
    Next component
4024     For k = 0 To UBound(components)
4025         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String, Optional ByVal components As Variant, Optional ByVal assemblyName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails. An assembly's view is read component by component (AddAssemblyEdges).
    Dim matrix As Variant, raw As Variant, found As Collection, record As Object
    Dim convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
4036     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
4038     matrix = view.ModelToViewTransform.ArrayData
4039     drop = ViewDrop(view)
4040     Set found = New Collection
4041     If IsArray(components) Then
4042         AddAssemblyEdges view, components, found, assemblyName
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
4045         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
4046         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
4047         AddEdgeRecords found, raw
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
4050     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
4051     chosen = -1
4052     For convert = 0 To 1
4053         ok = True
4054         For Each record In found
4055             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
4056             If record("kind") = "line" Then
4057                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
4060         If ok Then
4061             chosen = convert
4062             Exit For
        End If
    Next convert
4065     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
4066     spaceName = IIf(chosen = 0, "model", "view")
4067     For Each record In found
4068         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
4069         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
4070         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
4073             axis = record("axis")
4074             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
4076             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
4077             If Abs(size - 1#) > 0.000001 Then
4078                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
4080                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
4082                 record("faceOn") = 0
            Else
4084                 record("faceOn") = -1
            End If
4086             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
4089     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
4095     For Each record In records
4096         If record("kind") = "line" Then
4097             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
4098                 Set PlanSingle = record
4099                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
4108     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
4110     For Each key In record.Keys
4111         If IsObject(record(key)) Then
4112             Set copy(key) = record(key)
        Else
4114             copy(key) = record(key)
        End If
    Next key
4117     copy("rung") = rung
4118     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
4124     For Each record In records
4125         If record("kind") = "circle" Then
4126             If record("faceOn") = 1 Then
4127                 centre = record("a")
4128                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
4130                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
4131                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
4141     For Each record In records
4142         If record("kind") = "line" Then
4143             a = record("a")
4144             b = record("b")
4145             runX = b(0) - a(0)
4146             runY = b(1) - a(1)
4147             size = Sqr(runX * runX + runY * runY)
4148             If size > 0.000000001 Then
4149                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
4150                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
4151                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
4152                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
4153                         Set PlanLine = record
4154                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
4165     For Each record In records
4166         If record("kind") = "circle" Then
4167             If NearFlat(record("a"), point) Then
4168                 Set PlanReference = record
4169                 Exit Function
            End If
        End If
    Next record
4173     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
4180     For Each record In records
4181         If record("kind") = "circle" Then
4182             If record("faceOn") = 0 Then
4183                 centre = record("a")
4184                 axisFlat = record("flatAxis")
4185                 runX = point(0) - centre(0)
4186                 runY = point(1) - centre(1)
4187                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
4189                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
4190                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
4201     dx = second(0) - first(0)
4202     dy = second(1) - first(1)
4203     length = Sqr(dx * dx + dy * dy)
4204     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
4205     Set lineRecord = PlanSingle(records, first, second)
4206     If Not lineRecord Is Nothing Then
4207         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4209         DimensionPlan.Add lineRecord
4210         Exit Function
    End If
4212     Set one = PlanReference(records, first, dx / length, dy / length)
4213     Set two = PlanReference(records, second, dx / length, dy / length)
4214     If Not one Is Nothing And Not two Is Nothing Then
4215         If Not one Is two Then
4216             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4218             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4220             DimensionPlan.Add two
4221             Exit Function
        End If
    End If
4224     Set lineRecord = PlanDiameter(records, first, second, length)
4225     If Not lineRecord Is Nothing Then
4226         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4228         DimensionPlan.Add lineRecord
4229         Exit Function
    End If
4231     Set one = PlanRim(records, first, dx / length, dy / length)
4232     Set two = PlanRim(records, second, dx / length, dy / length)
4233     If one Is Nothing And two Is Nothing Then Exit Function
4234     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
4235     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
4236     If one Is Nothing Or two Is Nothing Then Exit Function
4237     If one("entity") Is two("entity") Then Exit Function
4238     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4240     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4242     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
4246     On Error GoTo Failed
4247     Pick entity, appendSelection, 0
4248     TryPick = True
4249     Exit Function
Failed:
4251     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
4257     For Each record In plan
4258         If Len(kinds) > 0 Then kinds = kinds & "+"
4259         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
4262     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
4264     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4266     doc.ClearSelection2 True
4267     Set pickView = view
4268     i = 0
4269     For Each record In plan
4270         If Not TryPick(record("entity"), i > 0) Then
4271             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
4273             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
4274             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
4276         i = i + 1
    Next record
4278     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
4280     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
4282     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
4284     Set display = doc.AddDimension2(textX, textY, 0#)
4285     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
4287     Set dimensionValue = display.GetDimension2(0)
4288     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
4290     measured = dimensionValue.SystemValue / 0.001
4291     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4293     doc.ClearSelection2 True
4294     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
4300     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
4302     Set view = drawingInterface.GetFirstView()
4303     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
4305         Set display = view.GetFirstDisplayDimension5()
4306         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
4308             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
4309             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
4311             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
4313             If seen.Exists(key) Then
4314                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
4317                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
4320             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
4323         Set view = view.GetNextView()
    Loop
4325     For i = LBound(expected) To UBound(expected)
4326         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
4328         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
4329         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
4331             seen.Remove key
        Else
4333             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
4337     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
4338     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
4345     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
4347     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
4348     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
4350     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
4351     If Err.Number = 0 Then SaveFile path
4352     failureNumber = Err.Number
4353     failure = Err.Description
4354     failingStep = stepLabel
4355     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
4357     app.SetUserPreferenceIntegerValue swDxfVersion, previous
4358     stepLabel = failingStep
4359     On Error GoTo 0
4360     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
4361     stepLabel = currentIdentity & ": DXF file check"
4362     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
4364     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
4366     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
4368     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
