Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.12.01.1 (the drawings package). It opens the parts read-only and never writes into that folder.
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
' Fixture Builder version 2026.12.01.1 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.12.01.1"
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
131     On Error GoTo Fatal
132     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
135     target = PackageOutputRoot()
136     finalMessage = PersonalPathReason(target)
137     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
139     Set app = Application.SldWorks
140     Set fs = CreateObject("Scripting.FileSystemObject")
141     runFolder = PackageNewestRun(target)
142     If Not IsUnattended() Then
143         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
145     runFolder = Trim$(runFolder)
146     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
147         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
149     If Len(runFolder) = 0 Then
150         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
151         Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
154     finalMessage = PackageRunFolderReason(runFolder)
155     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
157     If Not fs.FolderExists(runFolder) Then
158         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
159         GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
162     chosenFolder = runFolder
163     hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)
164     runFolder = PackageDescend(chosenFolder, descendNote, hideNames)
165     If Len(descendNote) > 0 Then
166         finalMessage = PackageRunFolderReason(runFolder)
167         If Len(finalMessage) > 0 Then GoTo Cleanup
        ' A personal run: no folder name in the log.
169         If Not hideNames Then
170             If Len(PersonalWhy(runFolder, True)) > 0 Then runFolder = PackageDescend(chosenFolder, descendNote, True)
        End If
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
175     finalMessage = PackageRunFolderNotice(runFolder, personalNote)
176     If Len(finalMessage) > 0 Then GoTo Cleanup
177     finalMessage = PackageTemplateRefusal()
178     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
180     noticeNote = NoticeStep(False)
181     If Len(noticeNote) = 0 Then
182         finalMessage = "Canceled at the user name notice. Nothing was drawn."
183         GoTo Cleanup
    End If
185     For i = 2 To 5
186         rbStatus(i) = ""
    Next i
188     sweepEmptied = ""
189     privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
190     Set nameHolds = CreateObject("Scripting.Dictionary")
191     Set nameFound = CreateObject("Scripting.Dictionary")
192     namesAllowed = False
193     privateKept = False
194     privateCount = 0
195     privateIds = ""
196     privateStuck = ""
197     sweepEmptiedCount = 0
198     sweepListFailed = False
199     sweepAnsiSkipped = False
200     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
202     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
203     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
205     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
207     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
208     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
210     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
212     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
213     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
215     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
217     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
218     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
220     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
222     revision = app.RevisionNumber()
223     pieces = Split(revision, ".")
224     swMajor = CLng(pieces(0))
225     version = CStr(CLng(pieces(0)) + 1992)
226     build = "0"
227     If UBound(pieces) > 0 Then
228         build = pieces(1)
229         For i = 2 To UBound(pieces)
230             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
234     EnsureFolder fs, target
235     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
237     folder = fs.BuildPath(target, outName)
238     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
240     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
241         attempt = attempt + 1
242         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
244         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
247     fs.CreateFolder folder
248     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
250     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
252     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder)) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
253     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
254     If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
255     If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
256     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
257     For i = 0 To PackageCount() - 1
258         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
261     NameFinish folder
262     If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
263     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
265     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
266     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
267     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
269     swept = True
270     sweepNotes = PrivacySweep(folder)
271     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
272     zipMade = False
273     If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)        ' a folder that could not be checked, or that still holds a private file, is never zipped
274     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
276     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
277     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
278     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
280     AppendLog folder, "setup", "finish", 0, 0, finishText
281     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
284     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
285     On Error Resume Next
286     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
287     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
288     Resume Cleanup
Cleanup:
290     On Error Resume Next
291     Err.Clear
292     If Len(scanTempDir) > 0 Then ScanTempRemove scanTempDir
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
294     If Len(folder) > 0 And Not swept Then
295         swept = True
296         sweepNotes = PrivacySweep(folder)
297         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
299     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
301     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
302     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
303     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
305     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
306     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
307     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
309     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
310     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
311     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
313     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
314     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
315     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
317     If Len(finalMessage) > 0 Then
318         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
320         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
322             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
325             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
327         Err.Clear
328         MsgBox PrivacyScrub(finishText), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
336     rootFolder = OUTPUT_FOLDER
337     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
338     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
339     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
345     If Not DriveRooted(runFolder) Then
346         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
354     note = ""
355     why = PersonalWhy(runFolder, True)
356     If Len(why) = 0 Then Exit Function
357     If IsUnattended() Then
358         note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
360         note = "run folder: personal (" & why & "); drawing anyway on OK"
361         Exit Function
    Else
363         note = "run folder: personal (" & why & "); cancelled"
    End If
365     PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
370     PackageCheckScope = "output folder and run folder"
371     If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageModelName() As String
    ' The assembly's own name (its file name without the extension): the one prefix a component name may carry and still be top-level.
    Dim fs As Object
377     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageModelName GetBaseName"
379     PackageModelName = fs.GetBaseName(packagePart)
End Function

Private Function PackageModelFiles() As Variant
    ' The model file names the drawings need, one each (a model two drawings share counts once).
    Dim names() As String, total As Long, i As Long, k As Long, fileName As String, seen As Boolean
385     ReDim names(0 To PackageCount() - 1)
386     For i = 0 To PackageCount() - 1
387         fileName = PackageModel(i) & PackageExtension(i)
388         seen = False
389         For k = 0 To total - 1
390             If names(k) = fileName Then seen = True
        Next k
392         If Not seen Then
393             names(total) = fileName
394             total = total + 1
        End If
    Next i
397     ReDim Preserve names(0 To total - 1)
398     PackageModelFiles = names
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, names As Variant, i As Long
404     Set fs = CreateObject("Scripting.FileSystemObject")
405     names = PackageModelFiles()
406     For i = 0 To UBound(names)
    stepLabel = currentIdentity & ": PackageHeldCount FileExists"
408         If fs.FileExists(folderPath & "\" & CStr(names(i))) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String, ByVal hide As Boolean) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String, shownOwn As String, shownInner As String
417     note = ""
418     PackageDescend = runFolder
419     If PackageHeldCount(runFolder) > 0 Then Exit Function
420     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageDescend GetFileName"
422     ownName = fs.GetFileName(runFolder)
    stepLabel = currentIdentity & ": PackageDescend GetFolder"
424     For Each child In fs.GetFolder(runFolder).SubFolders
        ' A junction or symbolic link (a reparse point) is never descended into.
    stepLabel = currentIdentity & ": PackageDescend Attributes"
427         If (child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1) Then
428             matches = matches + 1
429             Set found = child
        End If
    Next child
432     If matches <> 1 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Path"
434     If PackageHeldCount(found.Path) = 0 Then Exit Function
435     shownOwn = ownName
    stepLabel = currentIdentity & ": PackageDescend Name"
437     shownInner = found.Name
438     If hide Then
439         shownOwn = "(personal, name not logged)"
440         shownInner = "(personal, name not logged)"
    End If
    stepLabel = currentIdentity & ": PackageDescend Name"
443     If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
444         note = "run folder: " & shownOwn & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
446         note = "run folder: " & shownOwn & " holds no part files but one folder, " & shownInner & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    stepLabel = currentIdentity & ": PackageDescend Path"
449     PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String, names As Variant
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
456     Set fs = CreateObject("Scripting.FileSystemObject")
457     names = PackageModelFiles()
458     For i = 0 To UBound(names)
459         fileName = CStr(names(i))
    stepLabel = currentIdentity & ": PackageHoldsText FileExists"
461         If fs.FileExists(folderPath & "\" & fileName) Then
462             heldCount = heldCount + 1
463             If Len(held) > 0 Then held = held & ", "
464             held = held & fileName
        End If
466         If i < 2 Then wanted = wanted & fileName & ", "
    Next i
468     shown = held
469     If heldCount = 0 Then shown = wanted & "..."
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
471     folderCount = fs.GetFolder(folderPath).SubFolders.Count
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
473     otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
474     folderNoun = " folders"
475     If folderCount = 1 Then folderNoun = " folder"
476     fileNoun = " other files"
477     If otherCount = 1 Then fileNoun = " other file"
478     PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(UBound(names) + 1) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
484     On Error Resume Next
485     path = ResolveTemplate("drawing")
486     Err.Clear
487     On Error GoTo 0
488     If Len(path) > 0 Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
494     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
496     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
498     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
500         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
501             If best Is Nothing Then
502                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
504                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
509     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String, fs As Object
514     Set fs = CreateObject("Scripting.FileSystemObject")
515     noun = "drawings"
516     If total = 1 Then noun = "drawing"
517     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
519     If privateCount > 0 Then
    stepLabel = currentIdentity & ": FinishMessage GetBaseName"
521         counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing", " drawings") & " (" & privateIds & ") " & IIf(privateCount = 1, "is", "are") & " in the folder " & fs.GetBaseName(zipPath) & "-private, in the shared Public Documents folder, which other users of this computer can read; " & _
            IIf(privateCount = 1, "it is", "they are") & " not in the zip and not published. " & IIf(privateCount = 1, "It carries", "They carry") & " a personal name or path (the run folder is personal, as you agreed)."
    End If
524     If Not privateRun Then counts = Replace(counts, "(the run folder is personal, as you agreed)", "(see the privacy option lines)")
525     counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
526     If Len(privateStuck) > 0 Then
527         FinishMessage = counts & vbLf & "The zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): " & privateStuck & "; nothing was sent."
    ElseIf sweepListFailed Then
529         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent."
    ElseIf zipMade And privateCount > 0 And made = privateCount Then
531         FinishMessage = counts & vbLf & "Nothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send:" & vbLf & zipPath
    ElseIf zipMade Then
533         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
535         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
542     channel = FreeFile
543     Open folder & "\FixtureDrawings.log" For Append As #channel
544     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
547     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
556     On Error GoTo Failed
557     Set doc = Nothing
558     Set loadedDocs = Nothing
559     privateKept = False
560     attemptErrorsSaved = False
561     started = Timer
562     identity = PackageId(index)
563     currentIdentity = identity
564     currentFolder = folder
565     Set mitigations = CreateObject("Scripting.Dictionary")
566     Set primaryFailures = CreateObject("Scripting.Dictionary")
567     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
568     apiInputs = "": callInputs = ""
569     stepLabel = identity & ": preflight"
570     status = "failed"
571     files = "[]"
572     Set fs = CreateObject("Scripting.FileSystemObject")
573     Select Case PackageState(index)
        Case 1
575             status = "not_scripted"
576             message = PackageReason(index)
        Case Else
578             If major < 26 Then
579                 status = "not_scripted"
580                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
582                 status = "skipped"
583                 message = "the part file is not in this folder"
            Else
585                 AttemptPackage index, folder
586                 status = "ok"
587                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
588                 If privateRun Then
589                     NameHold identity & ".slddrw", "run folder held user name / profile folder", PersonalNameList(packageFolder)
590                     NameHold identity & ".pdf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
591                     NameHold identity & ".dxf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                End If
            End If
    End Select
595     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
598     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
599     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
600     status = "failed"
601     files = "[]"
602     Resume Finished
Finished:
604     On Error GoTo CleanupFailed
605     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
607         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
609         app.CloseDoc doc.GetTitle()
    End If
611     Set doc = Nothing
612     If Not loadedDocs Is Nothing Then
613         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
615             app.CloseDoc CStr(title)
        Next title
    End If
618     Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
620     If status <> "ok" Then
621         removeFailed = PackageRemoveFiles(folder, identity)
622         If Len(removeFailed) > 0 Then
623             AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
624             If privateRun Or privateKept Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed         ' still in the zipped folder: no zip
625             If Len(message) > 0 Then message = message & "; then "
626             message = message & "removing the files failed: " & removeFailed
627             files = "[]"
        End If
    End If
630     On Error GoTo ReportFailed
631     elapsed = Timer - started
632     If elapsed < 0 Then elapsed = elapsed + 86400#
633     PackageRow identity, status, message, files, version, build, elapsed
634     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
635     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
638     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    ' A row that already has an error keeps it; the close failure is added after it, never in its place.
640     If Len(message) > 0 Then
641         message = message & "; then closing failed: " & failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    Else
643         message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    End If
645     status = "failed"
646     files = "[]"
647     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
650     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub NamePrivateCount(ByVal identity As String)
654     privateCount = privateCount + 1
655     privateIds = privateIds & IIf(Len(privateIds) > 0, ", ", "") & identity
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
660     priorRows = resultRows
661     If Len(priorRows) > 0 Then priorRows = priorRows & ","
662     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""setup"":{""name_opt_in"":" & IIf(namesAllowed, "true", "false") & "},""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "" & "}"
666     resultRows = priorRows & resultRow
667     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
673     Set fs = CreateObject("Scripting.FileSystemObject")
674     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
676         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
678         If fs.FileExists(path) Then
    stepLabel = currentIdentity & ": PackageRemoveFiles Exists"
680             If nameHolds.Exists(identity & CStr(extension)) Then
681                 privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & identity & CStr(extension)
682                 GoTo KeepHeldFile
            End If
684             On Error Resume Next
685             Err.Clear
    stepLabel = currentIdentity & ": PackageRemoveFiles DeleteFile"
687             fs.DeleteFile path
688             If Err.Number <> 0 Then
689                 If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
690                 PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
691                 Err.Clear
            End If
693             On Error GoTo 0
        End If
KeepHeldFile:
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
704     identity = currentIdentity
705     Set loadedDocs = New Collection
706     Set fs = CreateObject("Scripting.FileSystemObject")
707     template = ResolveTemplate("drawing")
708     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
710     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
711     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
712     Require model, "The drawing model could not be opened"
713     Set packageModelDoc = model
    stepLabel = currentIdentity & ": AttemptPackage Add"
715     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
717     Set doc = app.NewDocument(template, 0, 0#, 0#)
718     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
720     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
722     attemptOldErrors = doc.ShowFeatureErrorDialog
723     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
725     doc.ShowFeatureErrorDialog = False
726     BuildPackage index
727     PackageFinish
728     BlankProperties
729     BuildPackageTitle index
730     native = identity & ".slddrw"
731     pdfFile = identity & ".pdf"
732     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
734     SaveFile fs.BuildPath(folder, native)
735     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
737     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
739     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
740     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
742     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
747     stepLabel = currentIdentity & ": " & kind & " file check"
748     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
750     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
752     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
754     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
758     packagePart = packageFolder & "\" & partFile
759     packageComponents = Empty
760     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
761     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
762     Set packageViews = CreateObject("Scripting.Dictionary")
763     Set packageRecords = CreateObject("Scripting.Dictionary")
764     Set packageDrops = CreateObject("Scripting.Dictionary")
765     Set packageSpaces = CreateObject("Scripting.Dictionary")
766     Set packageTitle = CreateObject("Scripting.Dictionary")
767     packageOrder = ""
768     packageDimCount = 0
769     packageRatioN = 1#
770     packageRatioD = 1#
771     packageSheetW = 0.297
772     packageSheetH = 0.21
773     packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
778     packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
786     Set fs = CreateObject("Scripting.FileSystemObject")
787     On Error Resume Next
    stepLabel = currentIdentity & ": PackageBomTemplate GetExecutablePath"
789     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": PackageBomTemplate GetExtensionName"
791     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": PackageBomTemplate BuildPath"
793     candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    stepLabel = currentIdentity & ": PackageBomTemplate FileExists"
795     found = fs.FileExists(candidate)
796     If Err.Number <> 0 Then
797         found = False
798         Err.Clear
    End If
800     On Error GoTo 0
801     If found Then
802         If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
803             AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
804             found = False
        End If
    End If
807     If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
808     PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
817     Set fs = CreateObject("Scripting.FileSystemObject")
818     Set baseView = packageViews("base")
819     x = fractionX * packageSheetW
820     y = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackagePartsList Name"
822     configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
823     template = PackageBomTemplate()
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
825     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackagePartsList GetName2"
827     callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": PackagePartsList SelectByID2" & " " & apiInputs & " " & callInputs
829     If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    stepLabel = currentIdentity & ": PackagePartsList InsertBomTable4"
831     Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
833     doc.ClearSelection2 True
834     Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
835     Set tableAnnotation = bomResult
836     Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
837     PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
843     If Len(text) = 0 Or Len(text) > 9 Then Exit Function
844     For i = 1 To Len(text)
845         If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
847     PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
853     text = Trim$(text)
854     opens = InStr(text, "<")
855     Do While opens > 0
856         closes = InStr(opens, text, ">")
857         If closes = 0 Then Exit Do
858         text = Left$(text, opens - 1) & Mid$(text, closes + 1)
859         opens = InStr(text, "<")
    Loop
861     text = LCase$(Trim$(text))
862     If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
863     PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    stepLabel = currentIdentity & ": PackagePartsListCheck RowCount"
873     rowCount = CLng(tableAnnotation.RowCount)
    stepLabel = currentIdentity & ": PackagePartsListCheck ColumnCount"
875     columnCount = CLng(tableAnnotation.ColumnCount)
876     header = -1
877     nameColumn = -1
878     quantityColumn = -1
879     For r = 0 To rowCount - 1
880         For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
882             cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
883             If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
884                 header = r
885                 quantityColumn = c
            End If
        Next c
    Next r
889     If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
890     For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
892         cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
893         If Len(headerText) > 0 Then headerText = headerText & " | "
894         headerText = headerText & cell
895         If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
897     If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
898     count = rowCount - 1
899     If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
900     ReDim names(count - 1)
901     ReDim quantities(count - 1)
902     ReDim used(count - 1)
903     i = 0
904     For r = 0 To rowCount - 1
905         If r <> header Then
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
907             names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
909             quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
910             If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
911             quantities(i) = CLng(quantityText)
912             If Len(got) > 0 Then got = got & ", "
913             got = got & names(i) & " " & CStr(quantities(i))
914             i = i + 1
        End If
    Next r
917     For k = 0 To UBound(rows)
918         matched = False
919         For i = 0 To count - 1
920             If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
921                 used(i) = True
922                 matched = True
923                 Exit For
            End If
        Next i
926         If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
928     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
935     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
937     values = sheetObject.GetProperties2()
938     If Err.Number <> 0 Then
939         Err.Clear
940         Exit Function
    End If
942     On Error GoTo 0
943     If Not IsArray(values) Then Exit Function
944     first = LBound(values)
945     If UBound(values) - first < 6 Then Exit Function
946     same = False
947     If UBound(values) - first >= 7 Then same = values(first + 7)
948     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
954     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
956     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
957     If found = wanted Then Exit Sub
958     mitigation = "drawing-" & what & "-set"
959     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
961     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
963     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
964     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
965     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
966     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
971     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
973     Set sheetObject = drawingInterface.GetCurrentSheet()
974     Require sheetObject, "The new drawing has no current sheet"
975     Set packageSheetObject = sheetObject
976     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
977     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
978     properties = PackageSheetProperties(sheetObject)
979     If paper >= 0 Then
980         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
981         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
982         If CLng(properties(0)) <> paper Then
983             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
986             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
987             properties = PackageSheetProperties(sheetObject)
988             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
989             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
990             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
993     If Not IsEmpty(properties) Then
994         packageSheetW = CDbl(properties(5))
995         packageSheetH = CDbl(properties(6))
    End If
997     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
999     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
1000     packageRatioN = numerator
1001     packageRatioD = denominator
1002     properties = PackageSheetProperties(sheetObject)
1003     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
1005         RecordMitigation "drawing-sheet-scale-from-views", True, True
1006         packageScalePending = True
1007         text = "unknown"
    Else
1009         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
1010         text = CStr(CBool(properties(4)))
    End If
1012     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
1018     wanted = packageRatioN / packageRatioD
1019     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1021     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
1023         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
1025         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1027         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1029         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
1030         If ownD = 0 Then
1031             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
1033             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
1036     If packageScalePending Then
1037         packageScalePending = False
1038         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
1045     doc.ClearSelection2 True
1046     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
1048     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
1049     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
1051     doc.ClearSelection2 True
1052     PackageCheckScale created, what, ownN, ownD
1053     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
1058     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
1060     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
1062     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
1064     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
1066     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
1067     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
1069     doc.ClearSelection2 True
1070     PackageCheckScale created, what, 0#, 0#
1071     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
1076     On Error Resume Next
1077     PackageViewAxis = ViewDrop(view)
1078     If Err.Number <> 0 Then
1079         PackageViewAxis = -1
1080         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
1085     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
1090     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1092     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
1094     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
1096     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1098     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
1105     matrix = view.ModelToViewTransform.ArrayData
1106     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
1110     If PackageViewAxis(view) <> axisIndex Then Exit Function
1111     If signValue <> 0 Then
1112         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
1114     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
1119     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
1120     found = PackageViewAxis(created)
1121     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
1124     matrix = created.ModelToViewTransform.ArrayData
1125     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
1126     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
1127     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
1128     Set packageViews("base") = created
1129     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
1131     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
1136     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
1137     found = PackageViewAxis(created)
1138     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
1140         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1142         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
1143         PackageDeleteView created
1144         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
1145         found = PackageViewAxis(created)
1146         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
1147         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
1149     Set packageViews(direction) = created
1150     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1152     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
1157     If numerator * packageRatioD <> denominator * packageRatioN Then
1158         ownN = numerator
1159         ownD = denominator
    End If
1161     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
1163     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
1164     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
1165     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
1167     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
1173     On Error Resume Next
1174     Set PackageTryPlan = DimensionPlan(records, first, second)
1175     failureNumber = Err.Number
1176     failure = Err.Description
1177     Err.Clear
1178     On Error GoTo 0
1179     If failureNumber <> 0 Then
1180         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
1181         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
1189     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
1191         If plan(k).Exists("rung") Then
1192             PackageRung = plan(k)("rung")
1193             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
1201     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
1203     Set display = view.GetFirstDisplayDimension5()
1204     Do While Not display Is Nothing
1205         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
1207         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
1210     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
1211     failure = Err.Number
1212     Err.Clear
1213     On Error GoTo 0
1214     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
    Dim outlined As Object, onlyOutlines As Collection, record As Object, silhouetteUsed As Boolean
1221     index = packageDimCount
1222     packageDimCount = packageDimCount + 1
1223     If index = 0 Then
1224         ReDim packageValues(0)
    Else
1226         ReDim Preserve packageValues(index)
    End If
1228     packageValues(index) = valueMm
1229     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
1230     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
1231     labels = Split(packageOrder, ",")
1232     For k = 0 To UBound(labels)
1233         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
1235         If Not packageRecords.Exists(key) Then
1236             Set activeView = packageViews(key)
1237             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1238             packageDrops(key) = drop
1239             packageSpaces(key) = spaceName
        End If
1241         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
1242         If Not plan Is Nothing Then
1243             chosen = key
1244             Exit For
        End If
    Next k
1247     If Len(chosen) = 0 And IsArray(packageComponents) Then
        ' A seating rim may be obscured by the other component: show hidden edges and ask again, never invent a reference.
1249         For k = 0 To UBound(labels)
1250             key = CStr(labels(k))
1251             Set activeView = packageViews(key)
    stepLabel = currentIdentity & ": PackageDimension SetDisplayMode3"
1253             If activeView.SetDisplayMode3(False, 1, False, False) Then
1254                 Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1255                 packageDrops(key) = drop
1256                 packageSpaces(key) = spaceName
1257                 Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, drop), FlatPoint(second, drop))
1258                 If Not plan Is Nothing Then
1259                     chosen = key
1260                     RecordMitigation "drawing-assembly-hidden-edges", True, True
1261                     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: hidden edges shown for the assembly dimension " & CStr(valueMm)
1262                     Exit For
                End If
            End If
        Next k
    End If
1267     Set outlined = CreateObject("Scripting.Dictionary")
1268     If Len(chosen) = 0 Then
        ' The side outline of a cylinder seen across its axis (the height of a pin) is a silhouette edge, not a model edge, so no edge list holds it. It is accepted
        ' only as ONE straight silhouette edge SolidWorks reports for the view (swViewEntityType_SilhouetteEdge) whose two ends are exactly the dimension's two
        ' points (never as one reference of a pair); the dimension is still read back at its value. A dimension that no edge or silhouette shows stays a miss.
1272         For k = 0 To UBound(labels)
1273             key = CStr(labels(k))
1274             Set activeView = packageViews(key)
1275             Set outlined(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName(), True)
1276             found = 0
1277             For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
1279                 If record.Exists("silhouette") Then found = found + 1
            Next record
    stepLabel = currentIdentity & ": PackageDimension GetName2"
1282             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & activeView.GetName2() & ": " & CStr(found) & " silhouette line" & IIf(found = 1, "", "s") & " read (swViewEntityType_SilhouetteEdge)"
1283             If found > 0 Then
1284                 Set onlyOutlines = New Collection
1285                 For Each record In outlined(key)
    stepLabel = currentIdentity & ": PackageDimension Exists"
1287                     If record.Exists("silhouette") Then onlyOutlines.Add record
                Next record
1289                 Set plan = PackageTryPlan(onlyOutlines, FlatPoint(first, drop), FlatPoint(second, drop))
1290                 If Not plan Is Nothing Then
    stepLabel = currentIdentity & ": PackageDimension Count"
1292                     If plan.Count = 1 Then
    stepLabel = currentIdentity & ": PackageDimension Exists"
1294                         If plan(1).Exists("silhouette") Then
1295                             chosen = key
1296                             silhouetteUsed = True
1297                             packageSpaces(key) = spaceName
1298                             RecordMitigation "drawing-dimension-silhouette-edge", True, True
    stepLabel = currentIdentity & ": PackageDimension GetName2"
1300                             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the silhouette edge of view " & activeView.GetName2() & " is the reference for the dimension " & CStr(valueMm)
1301                             Exit For
                        End If
                    End If
                End If
            End If
        Next k
    End If
1308     If Len(chosen) = 0 Then
1309         For k = 0 To UBound(labels)
1310             key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
1312             If outlined.Exists(key) Then
1313                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), outlined(key), valueMm)
            Else
1315                 AppendLog currentFolder, currentIdentity, "option", 0, 0, DrawingMiss(packageViews(key), packageRecords(key), valueMm)
            End If
        Next k
    End If
1319     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1320     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
1322     outline = activeView.GetOutline()
1323     rung = PackageRung(plan)
1324     If Len(rung) > 0 Then RecordMitigation rung, True, True
1325     On Error Resume Next
1326     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1327     failureNumber = Err.Number
1328     failure = Err.Description
1329     Err.Clear
1330     On Error GoTo 0
1331     If failureNumber <> 0 Then
1332         found = InStr(1, failure, "measured ", vbTextCompare)
1333         stopAt = 0
1334         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1336         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1337             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1339         Err.Raise failureNumber, , failure
    End If
1341     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1342     If silhouetteUsed Then fallbackSuccesses("drawing-dimension-silhouette-edge") = fallbackSuccesses("drawing-dimension-silhouette-edge") + 1
1343     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
1347         For k = 1 To plan.Count
1348             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
1351         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1352         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
1355     For k = 0 To plan.Count - 1
1356         If k > 0 Then text = text & " + "
1357         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
1360     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1367     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1368     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1369     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1370     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1371     For a = 0 To 1
1372         For b = 0 To 1
1373             For c = 0 To 1
1374                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1375                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1379     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1385     first = LBound(matrix)
1386     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1387     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1388     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
1400     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
1402     matrix = source.ModelToViewTransform.ArrayData
1403     For i = 0 To 2
1404         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
1407     outline = source.GetOutline()
1408     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1409     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1410     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1411     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1412     If PackageBoxFits(matrix, outline) Then
1413         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1417         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
1419         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1420         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1421         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1422         matrix = fitted
1423         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1425     For side = 0 To 1
1426         For i = 0 To 2
1427             point(i) = middle(i)
        Next i
1429         point(cutAxis) = coordinate * 0.001
1430         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1431         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1433     If vertical Then
1434         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1435         firstX = endPoint(0)(0)
1436         secondX = endPoint(0)(0)
1437         firstY = bottomEdge - SECTION_MARGIN
1438         secondY = topEdge + SECTION_MARGIN
    Else
1440         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1441         firstX = leftEdge - SECTION_MARGIN
1442         secondX = rightEdge + SECTION_MARGIN
1443         firstY = endPoint(0)(1)
1444         secondY = endPoint(0)(1)
    End If
1446     placeX = fractionX * packageSheetW
1447     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
1449     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
1451     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1453     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
1455     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1456     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1458     readText = ""
1459     On Error Resume Next
1460     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
1462     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
1464     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
1466     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1467     If Err.Number <> 0 Then
1468         readText = ""
1469         Err.Clear
    End If
1471     On Error GoTo 0
1472     If Len(readText) = 0 Then
1473         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1475         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1478     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1480         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1482         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
1484         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1486         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1487         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
1490     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1491     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1493     doc.ClearSelection2 True
1494     PackageCheckScale created, "section", 0#, 0#
1495     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
1497     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
1499     Set sectionData = created.GetSection()
1500     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
1502     labelText = CStr(sectionData.GetLabel())
1503     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1504     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
1506     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1512     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1513     If Len(listing) = 0 Then listing = "no dimensions"
1514     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1520     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
1522     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
1524     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
1526     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1527         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1529     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1535     shown = False
1536     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
1538     Set titleBlock = packageSheetObject.TitleBlock
1539     If Err.Number <> 0 Then
1540         Err.Clear
1541         Set titleBlock = Nothing
    End If
1543     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1545         notes = titleBlock.GetNotes()
1546         If Err.Number <> 0 Then
1547             Err.Clear
1548             notes = Empty
        End If
    End If
1551     On Error GoTo 0
1552     If Not titleBlock Is Nothing Then
1553         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1555         For Each key In packageTitle.Keys
1556             found = False
1557             If IsArray(notes) Then
1558                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1560                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1563             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1567     For Each key In packageTitle.Keys
1568         If Len(names) > 0 Then names = names & ", "
1569         names = names & CStr(key)
    Next key
1571     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1573         RecordMitigation "title-block-property-only", True, True
1574         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1575         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1577         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1582     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1586     Select Case index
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
1601     Select Case index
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
1617     PackageExtension = ".sldprt"
1618     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1624     PackageDocType = swDocPART
1625     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1630     Select Case index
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
1645     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1650     Select Case index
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
1665     Select Case index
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
1680     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1681     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1682     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1683     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1684     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1685     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1686     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1687     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1688     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1689     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1690     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1691     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1695     PackageProperty "Title", "F04a drawing"
1696     PackageProperty "DrawnBy", "Fixture Builder"
1697     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1701     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1702     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1703     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1704     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1705     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1706     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1707     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1708     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1709     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1710     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1711     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1715     PackageProperty "Title", "D04a drawing"
1716     PackageProperty "DrawnBy", "Fixture Builder"
1717     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1721     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1722     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1723     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1724     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1725     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1726     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1727     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1728     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1729     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1730     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1731     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1732     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1736     PackageProperty "Title", "D06a drawing"
1737     PackageProperty "DrawnBy", "Fixture Builder"
1738     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1742     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1743     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1744     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1745     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1746     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1747     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1748     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1749     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1750     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1751     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1752     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1753     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1757     PackageProperty "Title", "P03a drawing"
1758     PackageProperty "DrawnBy", "Fixture Builder"
1759     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1763     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1764     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1765     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1766     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1767     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1768     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1769     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1770     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1771     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1772     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1773     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1774     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1778     PackageProperty "Title", "P03b drawing"
1779     PackageProperty "DrawnBy", "Fixture Builder"
1780     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1784     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1785     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1786     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1787     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1788     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1789     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1790     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1791     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1792     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1793     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1794     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1795     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1796     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1800     PackageProperty "Title", "P07a drawing"
1801     PackageProperty "DrawnBy", "Fixture Builder"
1802     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1806     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1807     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1808     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1809     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1810     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1811     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1812     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1813     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1814     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1815     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1816     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1820     PackageProperty "Title", "P08a drawing"
1821     PackageProperty "DrawnBy", "Fixture Builder"
1822     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1826     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1827     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1828     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1829     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1830     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1831     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1832     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1833     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1834     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1835     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1836     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1837     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1841     PackageProperty "Title", "P06a drawing"
1842     PackageProperty "DrawnBy", "Fixture Builder"
1843     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1847     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1848     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1849     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1850     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1851     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1852     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1853     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1854     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1855     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1856     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1857     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1858     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1862     PackageProperty "Title", "P06b drawing"
1863     PackageProperty "DrawnBy", "Fixture Builder"
1864     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
1868     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
1869     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
1870     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1871     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1872     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1873     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1874     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1875     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
1876     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
1877     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1878     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
1879     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
1880     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
1884     PackageProperty "Title", "F10a drawing"
1885     PackageProperty "DrawnBy", "Fixture Builder"
1886     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
    ' Only FIXTURE_UNATTENDED=1 (a queued run). SESSIONNAME is empty inside SolidWorks' VBA on a normal desktop (2026.11.29.1 field run),
    ' so it must never decide this; the name box has its own 120 s timeout to Cancel.
1892     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
1898     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
1900     parent = fs.GetParentFolderName(path)
1901     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
1903     fs.CreateFolder path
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
1917     On Error Resume Next
1918     If variable = "MYDOCUMENTS" Then
1919         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
1921         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
1922         If value = "%" & variable & "%" Then value = ""
    End If
1924     If Err.Number <> 0 Then value = ""
1925     Err.Clear
1926     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
1931     pub = Replace(EnvText("PUBLIC"), "/", "\")
1932     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
1933         pub = Left$(pub, Len(pub) - 1)
    Loop
1935     If Len(pub) = 0 Then
1936         result = "C:\FixtureBuilder"
    Else
1938         result = pub & "\Documents\FixtureBuilder"
    End If
1940     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
1944     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
1952     inside = (Len(user) >= 3)
1953     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
1954     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
1958     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
1964     If Len(needle) > 0 Then
1965         pos = InStr(1, text, needle, vbBinaryCompare)
1966         Do While pos > 0 And Not found
1967             before = ""
1968             after = ""
1969             If pos > 1 Then before = Mid$(text, pos - 1, 1)
1970             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
1971             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
1972             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
1975     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
1980     If Len(needle) > 0 Then hit = (part = needle)
1981     If Len(needle) > 0 And Not hit Then
1982         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
1984     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
1989     p = LCase$(Replace(Trim$(path), "/", "\"))
1990     Do While Len(p) > 0 And Right$(p, 1) = "\"
1991         p = Left$(p, Len(p) - 1)
    Loop
1993     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
1997     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
2002     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
2003     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
2007     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
2014     t = Trim$(path)
2015     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
2025     p = NormalPath(path)
2026     profile = NormalPath(EnvText("USERPROFILE"))
2027     names(0) = LCase$(EnvText("USERNAME"))
2028     names(1) = LeafOf(profile)
2029     machines(0) = LCase$(EnvText("COMPUTERNAME"))
2030     machines(1) = LCase$(EnvText("USERDOMAIN"))
2031     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
2032     roots(0) = NormalPath(EnvText("OneDrive"))
2033     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
2034     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
2035     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
2036     parts = Split(p, "\")
2037     If identity Then
2038         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
2040     If Len(why) = 0 And identity Then
2041         For k = 0 To 3
2042             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
2045     If Len(why) = 0 And identity Then
2046         For k = 0 To 1
2047             If Len(names(k)) > 0 Then
2048                 For i = 0 To UBound(parts)
2049                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
2054     If Len(why) = 0 And identity Then
2055         For k = 0 To 2
2056             For i = 0 To UBound(parts)
2057                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
2061     If Len(why) = 0 And identity Then
2062         For i = 0 To UBound(parts)
2063             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
2066     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
2067     If Len(why) = 0 Then
2068         For i = 0 To UBound(parts) - 1
2069             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
2074     If Len(why) = 0 Then
2075         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
2077     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
2082     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
2083     If Len(why) = 0 Then
2084         PersonalPathReason = ""
    Else
2086         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
2092     why = PersonalWhy(path, True)
2093     If Len(why) = 0 Then
2094         PersonalTemplateReason = ""
    Else
2096         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
2104     For i = 1 To Len(text)
2105         ch = Mid$(text, i, 1)
2106         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
2107         result = result & ch
    Next i
2109     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
2114     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
2120     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
2126     result = text
2127     If Len(needle) > 0 Then
2128         If NameInsideComponents(LCase$(needle)) Then
2129             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
2130             result = regex.Replace(result, "$1" & marker)
        Else
2132             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
2133             result = regex.Replace(result, "$1" & marker)
        End If
    End If
2136     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
2147     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
2148     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
2149     result = text
2150     Set regex = CreateObject("VBScript.RegExp")
2151     regex.Global = True
2152     regex.IgnoreCase = True
2153     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2154     result = regex.Replace(result, "$1<user>$2<path>")
2155     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
2156     result = regex.Replace(result, "$1<user>")
2157     roots(0) = EnvText("USERPROFILE")
2158     roots(1) = EnvText("OneDrive")
2159     roots(2) = EnvText("OneDriveCommercial")
2160     roots(3) = EnvText("MYDOCUMENTS")
2161     roots(4) = EnvText("OneDriveConsumer")
2162     For k = 0 To 4
2163         If Len(roots(k)) > 0 Then
2164             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2165             result = regex.Replace(result, "<user>$1<path>")
2166             regex.Pattern = RootPattern(roots(k))
2167             result = regex.Replace(result, "<user>")
        End If
    Next k
2170     names(0) = EnvText("USERNAME")
2171     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2173     If Len(names(1)) > Len(names(0)) Then
2174         swap = names(0)
2175         names(0) = names(1)
2176         names(1) = swap
    End If
2178     machines(0) = EnvText("COMPUTERNAME")
2179     machines(1) = EnvText("USERDOMAIN")
2180     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2181     For k = 0 To 1
2182         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2184     For k = 0 To 2
2185         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2187     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2188     result = regex.Replace(result, "$1<share>")
2189     PrivacyScrub = result
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2194     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2200     On Error Resume Next
2201     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
2203     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
2205     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2206     If Err.Number <> 0 Then ZipReady = False
2207     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2213     On Error Resume Next
2214     Set fs = CreateObject("Scripting.FileSystemObject")
2215     If fs.FileExists(errorFile) Then
2216         Set stream = fs.OpenTextFile(errorFile, 1)
2217         text = stream.ReadAll
2218         stream.Close
    End If
2220     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2221     If Len(text) > 300 Then text = Left$(text, 300)
2222     If Len(text) = 0 Then text = "no error text"
2223     ZipErrorHead = PrivacyScrub(text)
2224     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2230     On Error Resume Next
2231     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2233     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2235     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2236     Err.Clear
End Sub

Private Sub ScanTempRemove(ByVal tempDir As String)
    ' The per-run scan folder under the Windows temp folder holds only files the scan wrote: remove them, then the empty folder.
    ' Never a recursive folder delete; an error here is left to the caller's Err check.
    Dim fs As Object
2243     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempRemove FolderExists"
2245     If Not fs.FolderExists(tempDir) Then Exit Sub
    stepLabel = currentIdentity & ": ScanTempRemove GetFolder"
2247     If fs.GetFolder(tempDir).Files.Count > 0 Then fs.DeleteFile fs.BuildPath(tempDir, "*"), True
2248     RmDir tempDir
End Sub

Private Function ScanTempInFolder(ByVal folder As String) As Boolean
    Dim fs As Object, item As Object
2253     On Error GoTo Failed
2254     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
2256     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
2258         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    Next item
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
2261     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
2263         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    stepLabel = currentIdentity & ": ScanTempInFolder Path"
2265         If ScanTempInFolder(item.Path) Then ScanTempInFolder = True: Exit Function
    Next item
2267     Exit Function
Failed:
2269     ScanTempInFolder = True
End Function

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
2276     ZipRemoveOld folder
2277     quotedFolder = Replace(folder, "'", "''")
2278     quotedZip = Replace(folder & ".zip", "'", "''")
2279     quotedError = Replace(errorFile, "'", "''")
2280     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
2284     code = CreateObject("WScript.Shell").Run(command, 0, True)
2285     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
2287     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2295     On Error GoTo Failed
2296     zipPath = folder & ".zip"
2297     Set fs = CreateObject("Scripting.FileSystemObject")
2298     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
2300     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
2302     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
2304     stream.Close
2305     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2307     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2309     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2311     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
2313     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2314     started = Now
2315     lastSize = -1
2316     Do While DateDiff("s", started, Now) < 120
2317         pause = Timer + 0.25
2318         Do While Timer >= pause - 0.25 And Timer < pause
2319             DoEvents
        Loop
2321         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
2323         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
2325         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
2327             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2328             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
2330                 If innerSpace.Items.Count >= wanted And size > 22 Then
2331                     If size = lastSize Then steady = steady + 1 Else steady = 0
2332                     If steady >= 8 Then
2333                         complete = True
2334                         Exit Do
                    End If
                End If
            End If
        End If
2339         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2342     ZipWithShell = complete And ZipReady(zipPath)
2343     Exit Function
Failed:
2345     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2351     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
2353         If mitigations.Exists(CStr(itemName)) Then
2354             If Len(text) > 0 Then text = text & " "
2355             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2358     ZipMitigationLine = "mitigations: " & text
End Function

Private Function PrivateRunExtra(ByVal folder As String) As String
    ' "" when the folder holds exactly the files a personal run may zip (results.json, FixtureDrawings.log) and no subfolder; else the other names
    ' (names only), or "a folder that could not be listed".
    Dim fs As Object, item As Object, names As String, leaf As String
2365     On Error GoTo unreadable
2366     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2368     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2370         leaf = LCase$(CStr(item.Name))
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2372         If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name)
    Next item
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2375     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2377         names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name) & " (a folder)"
    Next item
2379     PrivateRunExtra = names
2380     Exit Function
unreadable:
2382     PrivateRunExtra = "a folder that could not be listed"
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String, extra As String
2391     zipPath = folder & ".zip"
2392     errorFile = folder & "-zip-error.txt"
2393     On Error Resume Next
2394     ZipRemoveOld folder
    ' A personal run (the drawings package, after OK): every drawing is private and was moved out, so the folder must hold exactly results.json and
    ' FixtureDrawings.log. Checked before every zip route (both Compress-Archive tries and the Shell.Application fallback zip the whole folder):
    ' anything else there, or a folder that cannot be listed, means no zip.
2398     If ScanTempInFolder(folder) Then
2399         AppendLog folder, "setup", "zip", 0, 0, "zip refused: scan temp in output folder"
2400         Exit Function
    End If
2402     If Len(privateStuck) > 0 Then Exit Function
2403     If privateRun And Not namesAllowed Then
2404         extra = PrivateRunExtra(folder)
2405         If Len(extra) > 0 Then
2406             AppendLog folder, "setup", "zip", 0, 0, "zip: not made: on a personal run the folder may hold only results.json and FixtureDrawings.log; it also holds " & extra
2407             privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & extra
2408             MakeZip = False
2409             Exit Function
        End If
    End If
2412     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
2413     Err.Clear
2414     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
2415     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
2417     app.CloseAllDocuments True
2418     Err.Clear
2419     If ZipPowerShell(folder, errorFile) Then
2420         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
2421         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
2422         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
2423         MakeZip = True: Exit Function
    End If
2425     Err.Clear
2426     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
2427     RecordMitigation "zip-shell-application", True, True
2428     If ZipWithShell(folder) Then
2429         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
2430         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
2431         MakeZip = True
    Else
2433         Err.Clear
2434         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
2436     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
2441     needle = """status"":" & Quote(status) & ",""error"""
2442     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
2448     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
2449     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
2454     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
2456     TryTopologySelect = topology.Select4(appendSelection, data)
2457     Exit Function
Failed:
2459     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
2464     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
2465     mitigations(itemName) = mitigations(itemName) + 1
2466     If primaryFailed Then
2467         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
2468         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
2469         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
2475     For Each itemName In mitigations.Keys
2476         If Len(entries) > 0 Then entries = entries & " "
2477         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
2478         If primaryFailures.Exists(itemName) Then
2479             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2482     If Len(entries) = 0 Then entries = "none"
2483     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
2488     For Each itemName In mitigations.Keys
2489         If Len(entries) > 0 Then entries = entries & ","
2490         counts = "{""count"":" & CStr(mitigations(itemName))
2491         If primaryFailures.Exists(itemName) Then
2492             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
2494         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
2496     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
2501     Set fs = CreateObject("Scripting.FileSystemObject")
2502     If Len(tried) > 0 Then tried = tried & "; "
2503     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
2505     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
2512     Set fs = CreateObject("Scripting.FileSystemObject")
2513     Select Case kind
        Case "part"
2515             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
2517             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
2519             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
2521     If Len(override) > 0 Then
2522         candidate = TryTemplate(override, tried)
2523         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2526     defaultTemplate = app.GetUserPreferenceStringValue(preference)
2527     If Len(defaultTemplate) > 0 Then
2528         candidate = TryTemplate(defaultTemplate, tried)
2529         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2532     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
2534     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2536     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2538     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2540     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2542     extension = fs.GetExtensionName(filename)
2543     For Each folder In Split(folders, ";")
2544         folder = Trim$(CStr(folder))
2545         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2547             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
2548             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2550             match = fs.BuildPath(folder, "*." & extension)
2551             If Len(tried) > 0 Then tried = tried & "; "
2552             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
2554             If fs.FolderExists(folder) Then
2555                 match = Dir$(match)
2556                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2558                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
2559                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
2560                     match = Dir$()
                Loop
            End If
        End If
    Next folder
2565     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
2569     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
2575     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
2576     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
2577     ExportGuard path
2578     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
2583     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
2585     ext = LCase$(fs.GetExtensionName(path))
2586     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
2588     If Not fs.FileExists(path) Then Exit Sub
2589     On Error Resume Next
2590     If ext = "dxf" Then
2591         text = SweepRead(path)
2592         If Err.Number = 0 Then
2593             cleaned = PrivacyScrub(text)
2594             If cleaned <> text Then SweepWrite path, cleaned
        End If
    Else
2597         problem = PdfGuard(path)
    End If
2599     If Err.Number <> 0 Then
2600         problem = "could not be checked"
2601         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
2603     Err.Clear
2604     On Error GoTo 0
2605     If Len(problem) > 0 Then
2606         If ext = "pdf" Then
2607             privateKept = True
2608             pdfPrivateReason = problem
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
2610             NameHold fs.GetFileName(path), problem
2611             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & problem & "; held for the final privacy decision"
2612             Exit Sub
        End If
2614         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
2615         stepLabel = currentIdentity & ": pdf privacy check"
2616         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Sub NameHold(ByVal leaf As String, ByVal reason As String, Optional ByVal rawNames As String = "")
2621     If nameHolds Is Nothing Then Set nameHolds = CreateObject("Scripting.Dictionary")
2622     If nameHolds.Exists(leaf) Then
2623         If InStr(CStr(nameHolds(leaf)), reason) = 0 Then nameHolds(leaf) = CStr(nameHolds(leaf)) & "; " & reason
    Else
2625         nameHolds(leaf) = reason
    End If
2627     If nameFound Is Nothing Then Set nameFound = CreateObject("Scripting.Dictionary")
2628     If Len(rawNames) = 0 Then rawNames = NameValues(reason)
2629     If nameFound.Exists(leaf) Then
2630         If Len(rawNames) > 0 And InStr(CStr(nameFound(leaf)), rawNames) = 0 Then nameFound(leaf) = CStr(nameFound(leaf)) & IIf(Len(CStr(nameFound(leaf))) > 0, ", ", "") & rawNames
    Else
2632         nameFound(leaf) = rawNames
    End If
End Sub

Private Function PersonalNameList(ByVal path As String) As String
    Dim regex As Object, item As Object, words As Variant, word As Variant, result As String, data As String
2638     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PersonalNameList Global"
2640     regex.Global = True
    stepLabel = currentIdentity & ": PersonalNameList IgnoreCase"
2642     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PersonalNameList Pattern"
2644     regex.Pattern = "(^|[\\/])Users[\\/]([^\\/]+)"
    stepLabel = currentIdentity & ": PersonalNameList Execute"
2646     For Each item In regex.Execute(path)
    stepLabel = currentIdentity & ": PersonalNameList SubMatches"
2648         word = CStr(item.SubMatches(1))
2649         If InStr("|public|default|all users|shared|", "|" & LCase$(CStr(word)) & "|") = 0 Then result = CStr(word)
    Next item
2651     data = AsciiLower(BytesAsLatin1(path, "utf-8"))
2652     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2653     For Each word In words
2654         If Len(CStr(word)) > 0 Then
2655             If NeedleInBytes(data, AsciiLower(BytesAsLatin1(CStr(word), "utf-8")), False, NameInsideComponents(LCase$(CStr(word)))) Then
2656                 If InStr(1, result, CStr(word), vbTextCompare) = 0 Then result = result & IIf(Len(result) > 0, ", ", "") & CStr(word)
            End If
        End If
    Next word
2660     PersonalNameList = result
End Function

Private Function NameValues(ByVal reason As String) As String
    Dim words As Variant, kinds As Variant, k As Long, result As String, seen As Object
2665     Set seen = CreateObject("Scripting.Dictionary")
2666     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2667     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2668     For k = 0 To 4
2669         If Len(CStr(words(k))) > 0 And InStr(reason, CStr(kinds(k))) > 0 Then
2670             If Not seen.Exists(CStr(words(k))) Then
2671                 seen.Add CStr(words(k)), True
2672                 If Len(result) > 0 Then result = result & ", "
2673                 result = result & CStr(words(k))
            End If
        End If
    Next k
2677     NameValues = result
End Function

Private Function PlainPlace(ByVal reason As String) As String
    Dim note As Variant, parts As Variant, where As String, kinds As String, place As String
    Dim labels As String, joined As String, values As Variant, k As Long, result As String, seen As Object
2683     Set seen = CreateObject("Scripting.Dictionary")
2684     For Each note In Split(reason, "; ")
2685         parts = Split(CStr(note), " held ", 2)
2686         where = parts(0): kinds = ""
2687         If UBound(parts) > 0 Then kinds = " / " & parts(1) & " / "
2688         Select Case where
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
2699         labels = ""
2700         If InStr(kinds, " / user name / ") > 0 Then labels = labels & "|your name"
2701         If InStr(kinds, " / profile folder / ") > 0 Then labels = labels & "|your profile folder name"
2702         If InStr(kinds, " / computer name / ") > 0 Then labels = labels & "|computer name"
2703         If InStr(kinds, " / domain / ") > 0 Then labels = labels & "|domain name"
2704         If InStr(kinds, " / logon server / ") > 0 Then labels = labels & "|logon server name"
2705         joined = ""
2706         If Len(labels) > 0 Then
2707             values = Split(Mid$(labels, 2), "|")
2708             For k = 0 To UBound(values)
2709                 If k > 0 Then
2710                     If k = UBound(values) Then
2711                         joined = joined & " and "
                    Else
2713                         joined = joined & ", "
                    End If
                End If
2716                 joined = joined & values(k)
            Next k
        End If
2719         If Len(joined) > 0 And joined <> "your name" Then place = place & ": " & joined
    stepLabel = currentIdentity & ": PlainPlace Exists"
2721         If Not seen.Exists(place) Then
    stepLabel = currentIdentity & ": PlainPlace Add"
2723             seen.Add place, True
2724             If Len(result) > 0 Then result = result & "; "
2725             result = result & place
        End If
    Next note
2728     PlainPlace = result
End Function

Private Sub NameFinish(ByVal folder As String)
    Dim tail As String, rowPos As Long, mitigationPos As Long, activeCount As Long, rowAllowed As Boolean
    Dim fs As Object, key As Variant, listing As String, count As Long, answer As Long, regex As Object, rows As Object, row As Object, leafRx As Object, leaf As Object, held As Boolean, prefix As String, updated As String, target As String, reason As String, destination As String, number As Long, moves As Object, movedKey As Variant
2734     Set fs = CreateObject("Scripting.FileSystemObject")
2735     namesAllowed = False
2736     If nameHolds Is Nothing Then Exit Sub
2737     For Each key In nameHolds.Keys
2738         If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then
2739             activeCount = activeCount + 1
2740             If Len(CStr(nameFound(key))) > 0 Then
2741                 count = count + 1
2742                 If count <= 15 Then listing = listing & CStr(key) & ": " & CStr(nameFound(key)) & " (" & PlainPlace(CStr(nameHolds(key))) & ")" & vbCrLf
            End If
        End If
    Next key
2746     If activeCount = 0 Then Exit Sub
2747     If count > 15 Then listing = listing & "+" & CStr(count - 15) & " more" & vbCrLf
    ' This one window deliberately displays names. No name list goes through a log or result writer.
2749     If count > 0 And Not IsUnattended() Then answer = CreateObject("WScript.Shell").Popup("These files still contain your name as SolidWorks wrote it:" & vbCrLf & listing & vbCrLf & "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload." & vbCrLf & "Cancel: keep them out of the zip, in the -private folder next to it (not deleted).", 120, "SolidWorks fixtures", vbOKCancel + vbDefaultButton2 + vbInformation)
2750     If answer = -1 Then AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: no answer in 120 s, kept private"
2751     namesAllowed = (answer = vbOK)
2752     listing = ""
2753     For Each key In nameHolds.Keys
2754         If fs.FileExists(fs.BuildPath(folder, CStr(key))) And Len(CStr(nameFound(key))) > 0 Then listing = listing & IIf(Len(listing) > 0, ", ", "") & CStr(key)
    Next key
2756     If count > 0 Then
2757         If namesAllowed Then
2758             AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: allowed for " & CStr(count) & " file(s); " & listing
        Else
2760             AppendLog folder, "setup", "name opt-in", 0, 0, "not allowed, " & CStr(count) & " file(s) kept private; " & listing
        End If
    End If
2763     Set regex = CreateObject("VBScript.RegExp")
2764     regex.Global = True
2765     regex.Pattern = "\{""id"":""([^""]+)"",""status"":""ok"",""error"":""[^""]*"",""files"":\[[^\]]*\]"
2766     Set rows = regex.Execute(resultRows)
2767     Set leafRx = CreateObject("VBScript.RegExp")
2768     leafRx.Global = True
2769     leafRx.Pattern = """([^""]+)"""
2770     For Each row In rows
2771         prefix = row.Value
2772         listing = Mid$(prefix, InStr(prefix, """files"":") + 8)
2773         held = False
2774         rowAllowed = namesAllowed
2775         reason = ""
2776         For Each leaf In leafRx.Execute(listing)
2777             key = CStr(leaf.SubMatches(0))
2778             If nameHolds.Exists(key) Then
2779                 held = True
2780                 If InStr(reason, CStr(nameHolds(key))) = 0 Then reason = reason & IIf(Len(reason) > 0, "; ", "") & CStr(nameHolds(key))
2781                 If Len(CStr(nameFound(key))) = 0 Then rowAllowed = False
            End If
        Next leaf
2784         If held Then
2785             If rowAllowed Then
2786                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept as written: the volunteer allowed their name (pdf " & reason & ")"
2787                 RecordMitigation "name-allowed", False, True
2788                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "mitigations: name-allowed=1"
2789                 rowPos = InStr(resultRows, prefix)
2790                 mitigationPos = InStr(rowPos + Len(prefix), resultRows, """mitigations"":{") + Len("""mitigations"":{")
2791                 If mitigationPos > Len("""mitigations"":{") Then
2792                     tail = Mid$(resultRows, mitigationPos)
2793                     resultRows = Left$(resultRows, mitigationPos - 1) & """name-allowed"":{""count"":1}" & IIf(Left$(tail, 1) = "}", "", ",") & tail
                End If
            Else
2796                 On Error GoTo MoveFailed
2797                 Set moves = Nothing
2798                 target = folder & "-private"
2799                 If Not fs.FolderExists(target) Then fs.CreateFolder target
2800                 Set moves = CreateObject("Scripting.Dictionary")
2801                 updated = prefix
2802                 For Each leaf In leafRx.Execute(listing)
2803                     key = CStr(leaf.SubMatches(0))
2804                     destination = fs.BuildPath(target, CStr(key))
2805                     number = 2
2806                     Do While fs.FileExists(destination)
2807                         destination = fs.BuildPath(target, fs.GetBaseName(CStr(key)) & " (" & CStr(number) & ")." & fs.GetExtensionName(CStr(key)))
2808                         number = number + 1
                    Loop
2810                     fs.MoveFile fs.BuildPath(folder, CStr(key)), destination
2811                     moves.Add CStr(key), destination
2812                     updated = Replace(updated, Quote(CStr(key)), Quote(fs.GetFileName(destination) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"))
                Next leaf
2814                 updated = Replace(updated, "{""id"":", "{""private"":true,""id"":")
2815                 resultRows = Replace(resultRows, prefix, updated)
2816                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept private: the pdf " & reason & "; moved to " & fs.GetFileName(target) & "; not in the zip and not published"
2817                 NamePrivateCount CStr(row.SubMatches(0))
            End If
        End If
NameNextRow:
2821         On Error GoTo 0
    Next row
2823     For Each key In nameHolds.Keys
2824         If Not namesAllowed Or Len(CStr(nameFound(key))) = 0 Then
2825             If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & CStr(key)
        End If
    Next key
2828     resultRows = Replace(resultRows, """name_opt_in"":false", """name_opt_in"":" & IIf(namesAllowed, "true", "false"))
2829     WriteUtf8 fs.BuildPath(folder, "results.json"), "[" & resultRows & "]"
2830     Exit Sub
MoveFailed:
2832     reason = Err.Description
2833     On Error Resume Next
2834     If Not moves Is Nothing Then
2835         For Each movedKey In moves.Keys
2836             fs.MoveFile CStr(moves(movedKey)), fs.BuildPath(folder, CStr(movedKey))
        Next movedKey
    End If
2839     On Error GoTo 0
2840     updated = Left$(prefix, InStr(prefix, Quote("files") & ":") + Len(Quote("files") & ":") - 1) & listing
2841     updated = Replace(updated, Quote("status") & ":" & Quote("ok"), Quote("status") & ":" & Quote("failed"))
2842     updated = Replace(updated, Quote("error") & ":" & Quote(""), Quote("error") & ":" & Quote("kept in place, not zipped: could not move to the -private folder (" & reason & ")"))
2843     resultRows = Replace(resultRows, prefix, updated)
2844     tail = NameCleanupFailed(fs, folder, listing, leafRx)
2845     If Len(tail) = 0 Then tail = "private move failed"
2846     If Len(tail) > 0 Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & tail
2847     Err.Clear
2848     Resume NameNextRow
End Sub

Private Function NameCleanupFailed(ByVal fs As Object, ByVal folder As String, ByVal listing As String, ByVal leafRx As Object) As String
    Dim leaf As Object, key As String, failed As String
2853     On Error Resume Next
2854     For Each leaf In leafRx.Execute(listing)
2855         key = CStr(leaf.SubMatches(0))
2856         If fs.FileExists(fs.BuildPath(folder, key)) Then failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2857         If Err.Number <> 0 Then
2858             failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2859             Err.Clear
        End If
    Next leaf
2862     NameCleanupFailed = failed
End Function

Private Function PdfBigEndianHit(ByVal data As String, ByVal word As String, ByVal wholeWord As Boolean) As Boolean
    ' Swap only the short needle, not millions of file bytes; the zero byte belongs to the preceding BE character.
    Dim little As String, needle As String, i As Long, pos As Long, before As String, after As String
2868     little = BytesAsLatin1(word, "unicode")
2869     For i = 1 To Len(little) - 1 Step 2
2870         needle = needle & Mid$(little, i + 1, 1) & Mid$(little, i, 1)
    Next i
2872     needle = AsciiLower(needle)
2873     If Len(needle) = 0 Then Exit Function
2874     pos = InStr(1, data, needle, vbBinaryCompare)
2875     Do While pos > 0
2876         before = ""
2877         after = ""
2878         If pos > 2 Then
2879             If Mid$(data, pos - 2, 1) = ChrW(0) Then before = Mid$(data, pos - 1, 1)
        End If
2881         If pos + Len(needle) < Len(data) Then
2882             If Mid$(data, pos + Len(needle), 1) = ChrW(0) Then after = Mid$(data, pos + Len(needle) + 1, 1)
        End If
2884         If wholeWord Then
2885             If Not IsAsciiAlnum(before) And Not IsAsciiAlnum(after) Then PdfBigEndianHit = True: Exit Function
        Else
2887             If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then PdfBigEndianHit = True: Exit Function
        End If
2889         pos = InStr(pos + 1, data, needle, vbBinaryCompare)
    Loop
End Function

Private Function PdfKind(ByVal data As String) As String
    Dim words As Variant, kinds As Variant, k As Long, word As String, f As Variant, scan As String
2895     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2896     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2897     scan = AsciiLower(data)
2898     For k = 0 To 4
2899         word = CStr(words(k))
2900         If Len(word) > 0 Then
2901             For Each f In Array(word, LCase$(word), UCase$(word))
2902                 If NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "utf-8")), False, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "unicode")), True, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(AnsiAsLatin1(CStr(f))), False, NameInsideComponents(LCase$(word))) Or PdfBigEndianHit(scan, CStr(f), NameInsideComponents(LCase$(word))) Then
2903                     If InStr(PdfKind, CStr(kinds(k))) = 0 Then PdfKind = PdfKind & IIf(Len(PdfKind) > 0, " / ", "") & CStr(kinds(k))
2904                     Exit For
                End If
            Next f
        End If
    Next k
End Function

Private Function PdfXmpDecoded(ByVal value As String, ByRef invalid As Boolean) As String
    Dim i As Long, finish As Long, token As String, digits As String, result As String, ch As String
    Dim code As Double, radix As Long, digit As Long, k As Long, wide As String
2914     invalid = False
2915     i = 1
2916     Do While i <= Len(value)
2917         ch = Mid$(value, i, 1)
2918         If ch = "&" Then
2919             finish = InStr(i + 1, value, ";")
2920             If finish = 0 Then GoTo InvalidReference
2921             token = Mid$(value, i + 1, finish - i - 1)
2922             Select Case token
                Case "amp": ch = "&"
                Case "lt": ch = "<"
                Case "gt": ch = ">"
                Case "quot": ch = ChrW(34)
                Case "apos": ch = "'"
                Case Else
2929                     radix = 10
2930                     If Left$(token, 1) <> "#" Then GoTo InvalidReference
2931                     digits = Mid$(token, 2)
2932                     If Left$(digits, 1) = "x" Then radix = 16: digits = Mid$(digits, 2)
2933                     If Len(digits) = 0 Then GoTo InvalidReference
2934                     code = 0
2935                     For k = 1 To Len(digits)
2936                         digit = InStr(1, "0123456789abcdef", LCase$(Mid$(digits, k, 1)), vbBinaryCompare) - 1
2937                         If digit < 0 Or digit >= radix Then GoTo InvalidReference
2938                         code = code * radix + digit
2939                         If code > 1114111 Then GoTo InvalidReference
                    Next k
2941                     If Not (code = 9 Or code = 10 Or code = 13 Or (code >= 32 And code <= 55295) Or (code >= 57344 And code <= 65533) Or code >= 65536) Then GoTo InvalidReference
2942                     If code < 65536 Then
2943                         wide = ChrW(IIf(code > 32767, code - 65536, code))
                    Else
2945                         code = code - 65536
2946                         wide = ChrW(55296 + Int(code / 1024) - 65536) & ChrW(56320 + (CLng(code) Mod 1024) - 65536)
                    End If
2948                     ch = BytesAsLatin1(wide, "utf-8")
            End Select
2950             i = finish
        End If
2952         result = result & ch
2953         i = i + 1
    Loop
2955     PdfXmpDecoded = result
2956     Exit Function
InvalidReference:
2958     invalid = True
End Function

Private Function PdfDecoded(ByVal value As String) As String
    Dim i As Long, c As String, result As String, digits As String, code As Long, k As Long
2963     i = 2
2964     Do While i < Len(value)
2965         c = Mid$(value, i, 1)
2966         If Left$(value, 1) = "<" Then
2967             If InStr("0123456789abcdefABCDEF", c) > 0 Then digits = digits & c
        ElseIf c = "\" Then
2969             i = i + 1
2970             c = Mid$(value, i, 1)
2971             If c >= "0" And c <= "7" Then
2972                 code = 0
2973                 k = 0
2974                 Do While i < Len(value) And k < 3
2975                     c = Mid$(value, i, 1)
2976                     If c < "0" Or c > "7" Then Exit Do
2977                     code = code * 8 + CLng(c)
2978                     i = i + 1
2979                     k = k + 1
                Loop
2981                 result = result & ChrW(code And 255)
2982                 i = i - 1
            Else
2984                 If c = vbCr Or c = vbLf Then
2985                     If c = vbCr And Mid$(value, i + 1, 1) = vbLf Then i = i + 1
                Else
2987                     If c = "n" Then c = vbLf
2988                     If c = "r" Then c = vbCr
2989                     If c = "t" Then c = vbTab
2990                     If c = "b" Then c = ChrW(8)
2991                     If c = "f" Then c = ChrW(12)
2992                     result = result & c
                End If
            End If
        Else
2996             result = result & c
        End If
2998         i = i + 1
    Loop
3000     If Left$(value, 1) = "<" Then
3001         If Len(digits) Mod 2 = 1 Then digits = digits & "0"
3002         For i = 1 To Len(digits) Step 2
3003             result = result & ChrW(CLng("&H" & Mid$(digits, i, 2)))
        Next i
    End If
3006     If Left$(result, 2) = ChrW(254) & ChrW(255) Then
3007         digits = ""
3008         For i = 3 To Len(result) - 1 Step 2
3009             digits = digits & Mid$(result, i + 1, 1) & Mid$(result, i, 1)
        Next i
3011         result = digits
    End If
3013     PdfDecoded = result
End Function

Private Function PdfInStream(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, finish As Long
3018     start = InStrRev(Left$(data, pos), "stream" & vbLf)
3019     If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
3020     Do While start > 1
3021         If Not IsAsciiAlnum(Mid$(data, start - 1, 1)) Then Exit Do
3022         finish = start - 1
3023         start = InStrRev(Left$(data, finish), "stream" & vbLf)
3024         If start = 0 Then start = InStrRev(Left$(data, finish), "stream" & vbCr)
    Loop
3026     If start > 0 Then
3027         finish = InStr(start, data, "endstream")
3028         PdfInStream = (finish = 0 Or pos < finish)
    End If
End Function

Private Function PdfNameDecoded(ByVal itemName As String) As String
    ' Decodes #xx escapes in a PDF name; the invalid-hex form keeps its # so it never matches a known key.
    Dim i As Long, result As String, code As String
3035     i = 1
3036     Do While i <= Len(itemName)
3037         code = Mid$(itemName, i + 1, 2)
3038         If Mid$(itemName, i, 1) = "#" And code Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
3039             result = result & ChrW(CLng("&H" & code))
3040             i = i + 3
        Else
3042             result = result & Mid$(itemName, i, 1)
3043             i = i + 1
        End If
    Loop
3046     PdfNameDecoded = result
End Function

Private Function PdfLiteralEnd(ByVal data As String, ByVal start As Long, ByVal limit As Long) As Long
    ' 1-based position of the ")" that closes the literal string opened at start (nested parentheses counted, backslash escapes skipped); 0 when it never closes.
    Dim depth As Long, i As Long, c As String
3052     i = start
3053     Do While i <= limit
3054         c = Mid$(data, i, 1)
3055         If c = "\" Then
3056             i = i + 1
        ElseIf c = "(" Then
3058             depth = depth + 1
        ElseIf c = ")" Then
3060             depth = depth - 1
3061             If depth = 0 Then PdfLiteralEnd = i: Exit Function
        End If
3063         i = i + 1
    Loop
End Function

Private Function PdfDictionaryBefore(ByVal data As String, ByVal keyword As Long) As String
    ' The dictionary (nested ones included) that ends just before the "stream" keyword at keyword; "" when none does.
    Dim head As String, depth As Long, i As Long, pair As String
3070     head = RTrim$(Left$(data, keyword - 1))
3071     If Right$(head, 2) <> ">>" Then Exit Function
3072     depth = 1
3073     i = Len(head) - 2
3074     Do While i > 1 And depth > 0
3075         pair = Mid$(head, i - 1, 2)
3076         If pair = ">>" Then depth = depth + 1: i = i - 1
3077         If pair = "<<" Then depth = depth - 1: i = i - 1
3078         If depth > 0 Then i = i - 1
    Loop
3080     If depth <> 0 Then Exit Function
3081     PdfDictionaryBefore = Mid$(head, i)
End Function

Private Function PdfPlainMetadata(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, head As String, regex As Object
3086     If Not PdfInStream(data, pos) Then Exit Function
3087     start = InStrRev(Left$(data, pos), "stream")
3088     head = PdfDictionaryBefore(data, start)
3089     If Len(head) = 0 Then Exit Function
3090     head = PdfNameDecoded(head)
3091     Set regex = CreateObject("VBScript.RegExp")
3092     regex.Pattern = "/Type\s*/Metadata\b"
3093     If Not regex.Test(head) Then Exit Function
3094     regex.Pattern = "/Filter\b"
3095     If regex.Test(head) Then Exit Function
3096     PdfPlainMetadata = True
End Function

Private Function PdfClass(ByVal dictionary As String) As String
    ' "/Type /Page /Filter /FlateDecode" of a dictionary: only names from a short list of structural ones are ever written (any other is "/other"), never a value.
    Dim regex As Object, found As Object, typeName As String, filterName As String
3102     dictionary = PdfNameDecoded(dictionary)
3103     Set regex = CreateObject("VBScript.RegExp")
3104     regex.Pattern = "/Type\s*/([A-Za-z0-9]+)"
3105     Set found = regex.Execute(dictionary)
3106     If found.Count = 0 Then
3107         typeName = "no /Type"
    Else
3109         typeName = CStr(found(0).SubMatches(0))
3110         If InStr("|Metadata|ObjStm|XObject|Page|Pages|Catalog|Font|FontDescriptor|XRef|Annot|ExtGState|Pattern|Group|", "|" & typeName & "|") = 0 Then typeName = "other"
3111         typeName = "/Type /" & typeName
    End If
3113     regex.Pattern = "/Filter\s*\[?\s*/([A-Za-z0-9]+)"
3114     Set found = regex.Execute(dictionary)
3115     If found.Count = 0 Then
3116         filterName = "no /Filter"
    Else
3118         filterName = CStr(found(0).SubMatches(0))
3119         If InStr("|FlateDecode|ASCIIHexDecode|ASCII85Decode|LZWDecode|DCTDecode|", "|" & filterName & "|") = 0 Then filterName = "other"
3120         filterName = "/Filter /" & filterName
    End If
3122     PdfClass = typeName & " " & filterName
End Function

Private Function PdfSpot(ByVal data As String, ByVal pos As Long) As String
    ' Where a hit is, without the hit: its byte offset, and the object holding it (a stream: its dictionary's /Type and /Filter; a plain object: its /Type and /Filter;
    ' else the header, a cross-reference table or the trailer).
    Dim start As Long, dictionary As String, regex As Object, found As Object, last As Long, closeAt As Long, objectEnd As Long
3129     PdfSpot = IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "byte " & CStr(pos - 1) & " of " & CStr(Len(data))
3130     If Len(pdfSpotScope) > 0 Then Exit Function
3131     If PdfInStream(data, pos) Then
3132         start = InStrRev(Left$(data, pos), "stream" & vbLf)
3133         If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
3134         If start = 0 Then
3135             PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
        Else
3137             dictionary = PdfDictionaryBefore(data, start)
3138             If Len(dictionary) = 0 Then
3139                 PdfSpot = PdfSpot & ", in a stream whose dictionary could not be read"
            Else
3141                 PdfSpot = PdfSpot & ", in a stream, " & PdfClass(dictionary)
            End If
        End If
3144         Exit Function
    End If
3146     Set regex = CreateObject("VBScript.RegExp")
3147     regex.Global = True
3148     regex.Pattern = "\b\d+\s+\d+\s+obj\b"
3149     Set found = regex.Execute(Left$(data, pos))
3150     If found.Count = 0 Then
3151         PdfSpot = PdfSpot & ", before the first object (the header)"
3152         Exit Function
    End If
3154     last = found(found.Count - 1).FirstIndex + found(found.Count - 1).Length + 1
3155     closeAt = InStr(last, data, "endobj")
3156     If closeAt > 0 And closeAt < pos Then
3157         PdfSpot = PdfSpot & ", between objects (the cross-reference table or the trailer)"
3158         Exit Function
    End If
3160     objectEnd = last + 4096
3161     If closeAt > 0 And closeAt < objectEnd Then objectEnd = closeAt
3162     PdfSpot = PdfSpot & ", in an object, " & PdfClass(Mid$(data, last, objectEnd - last))
End Function

Private Function PdfKindRegion(ByVal data As String) As Long
    ' The 1-based position where the first name PdfKind finds in data ends: found by 768-byte window, then by halving the window (1 when none does or the data is over 256 KB).
    Dim start As Long, windowText As String, low As Long, high As Long, middle As Long
3168     PdfKindRegion = 1
3169     If Len(data) > 262144 Then Exit Function
3170     For start = 1 To Len(data) Step 512
3171         windowText = Mid$(data, start, 768)
3172         If Len(PdfKind(windowText)) > 0 Then
3173             low = 1
3174             high = Len(windowText)
3175             Do While low < high
3176                 middle = (low + high) \ 2
3177                 If Len(PdfKind(Left$(windowText, middle))) > 0 Then
3178                     high = middle
                Else
3180                     low = middle + 1
                End If
            Loop
3183             PdfKindRegion = start + low - 1
3184             Exit Function
        End If
    Next start
End Function

Private Sub PdfAddSpot(ByVal kind As String, ByVal data As String, ByVal pos As Long)
    ' Remember an unexplained ("elsewhere") hit: its kind and where it is. PdfLogSpots writes them once the decode helper has run, so each line says the helper's real status.
3191     pdfSpots = pdfSpots & kind & "|" & PdfSpot(data, pos) & vbLf
End Sub

Private Sub PdfLogSpots()
    Dim entry As Variant, cut As Long
3196     For Each entry In Split(pdfSpots, vbLf)
3197         If Len(CStr(entry)) > 0 Then
3198             cut = InStr(CStr(entry), "|")
3199             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at " & Mid$(CStr(entry), cut + 1) & " held " & Left$(CStr(entry), cut - 1) & "; decode helper " & scanHelperStatus
        End If
    Next entry
3202     pdfSpots = ""
End Sub

Private Function PdfPlan(ByVal data As String, ByRef cleaned As String, ByRef unsafe As Boolean) As String
    Dim outside As String, fieldStack As Collection, allowed As Boolean, invalidReference As Boolean, decodedKind As String
    Dim streamSpans As Object, streamAt As Long, skipTo As Long, literalEnd As Long, literalLimit As Long, inRaw As Boolean, keyName As String
    Dim regex As Object, found As Object, item As Object, value As String, kind As String, where As String, notes As String, pos As Long, replacement As String, field As String, node As Object, nodes As Object, packet As Object, packets As Object
3209     cleaned = data
3210     unsafe = False
3211     On Error GoTo PlanStopped
3212     pdfPhase = "string scan"
3213     Set regex = CreateObject("VBScript.RegExp")
3214     regex.Global = True
3215     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
3216     Set streamSpans = regex.Execute(data)
3217     regex.Pattern = "(/([A-Za-z0-9#]+)\s*)?(\(|<([0-9a-fA-F\s]*)>)"
3218     Set found = regex.Execute(data)
3219     skipTo = 0
3220     For Each item In found
3221         If item.FirstIndex < skipTo Then GoTo StringDone
3222         value = CStr(item.SubMatches(2))
3223         pos = item.FirstIndex + Len(item.Value) - Len(value) + 1
3224         If value = "(" Then
            ' A real scanner: nested parentheses and backslash escapes. Inside a raw stream it stops at the stream's end.
3226             literalLimit = Len(data)
3227             inRaw = False
3228             Do While streamAt < streamSpans.Count
3229                 If streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length >= pos Then Exit Do
3230                 streamAt = streamAt + 1
            Loop
3232             If streamAt < streamSpans.Count Then
3233                 If streamSpans.Item(streamAt).FirstIndex < pos Then inRaw = True: literalLimit = streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length
            End If
3235             literalEnd = PdfLiteralEnd(data, pos, literalLimit)
3236             If literalEnd = 0 Then
3237                 If inRaw Then
3238                     skipTo = literalLimit
3239                     GoTo StringDone
                End If
3241                 If Len(notes) > 0 Then notes = notes & "; "
3242                 kind = PdfKind(data)
3243                 If Len(kind) = 0 Then kind = "an unknown name kind"
3244                 notes = notes & "elsewhere held " & kind
3245                 PdfAddSpot kind, data, pos
3246                 unsafe = True
3247                 Exit For
            End If
3249             value = Mid$(data, pos, literalEnd - pos + 1)
3250             skipTo = literalEnd
        End If
3252         kind = PdfKind(PdfDecoded(value))
3253         If Len(kind) > 0 Then
3254             keyName = PdfNameDecoded(CStr(item.SubMatches(1)))
3255             where = "/" & keyName
3256             If InStr("|Author|Title|Creator|Producer|Subject|Keywords|", "|" & keyName & "|") = 0 Or Len(keyName) = 0 Then where = "elsewhere": unsafe = True
3257             If InStrRev(Left$(data, item.FirstIndex), "<<") <= InStrRev(Left$(data, item.FirstIndex), ">>") Then where = "elsewhere": unsafe = True
3258             If PdfInStream(data, pos) Then where = "inside a content stream": unsafe = True
3259             If Len(notes) > 0 Then notes = notes & "; "
3260             notes = notes & where & " held " & kind
3261             If where = "elsewhere" Then PdfAddSpot kind, data, pos
3262             If where <> "inside a content stream" And where <> "elsewhere" Then
3263                 replacement = "(" & String$(Len(value) - 2, "x") & ")"
3264                 If Left$(value, 1) = "<" Then replacement = "<" & String$(Len(value) - 2, "0") & ">"
3265                 Mid$(cleaned, pos, Len(value)) = replacement
            End If
        End If
StringDone:
    Next item
3270     pdfPhase = "xmp scan"
3271     regex.Pattern = "<(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)\b[\s\S]*?</(x:xmpmeta|xmpmeta|dc:creator|xmp:CreatorTool|pdf:Producer|dc:title|dc:description|pdf:Keywords)>"
3272     Set packets = regex.Execute(data)
3273     For Each packet In packets
3274         regex.Pattern = "<[^>]*>|[^<]+"
3275         Set nodes = regex.Execute(packet.Value)
3276         field = "elsewhere"
3277         Set fieldStack = New Collection
3278         For Each node In nodes
3279             value = node.Value
3280             decodedKind = PdfKind(PdfXmpDecoded(value, invalidReference))
3281             If invalidReference Then
3282                 If Len(notes) > 0 Then notes = notes & "; "
3283                 notes = notes & "elsewhere held an unknown name kind"
3284                 PdfAddSpot "an unknown name kind", data, packet.FirstIndex + node.FirstIndex + 1
3285                 unsafe = True
            End If
3287             If Left$(value, 1) = "<" Then
3288                 If Len(decodedKind) > 0 Then
3289                     If Len(notes) > 0 Then notes = notes & "; "
3290                     notes = notes & "elsewhere held " & decodedKind
3291                     PdfAddSpot decodedKind, data, packet.FirstIndex + node.FirstIndex + 1
3292                     unsafe = True
                End If
3294                 If Left$(value, 2) = "</" Then
3295                     field = "elsewhere"
3296                     If fieldStack.Count > 0 Then
3297                         field = CStr(fieldStack(fieldStack.Count))
3298                         fieldStack.Remove fieldStack.Count
                    End If
                ElseIf Left$(value, 2) <> "<?" And Left$(value, 2) <> "<!" And Right$(value, 2) <> "/>" Then
3301                     fieldStack.Add field
3302                     allowed = False
3303                     For Each item In Array("dc:creator", "xmp:CreatorTool", "pdf:Producer", "dc:title", "dc:description", "pdf:Keywords")
3304                         regex.Pattern = "^<" & CStr(item) & "(\s|>|/)"
3305                         If regex.Test(value) Then field = CStr(item): allowed = True
                    Next item
3307                     If Not allowed Then
3308                         regex.Pattern = "^<rdf:(Seq|Bag|Alt|li)\b"
3309                         If Not regex.Test(value) Then field = "elsewhere"
                    End If
                End If
            Else
3313                 kind = decodedKind
3314                 If Len(kind) > 0 Then
3315                     pos = packet.FirstIndex + node.FirstIndex + 1
3316                     where = field
3317                     If PdfInStream(data, pos) And Not PdfPlainMetadata(data, pos) Then where = "inside a content stream"
3318                     If Len(notes) > 0 Then notes = notes & "; "
3319                     notes = notes & where & " held " & kind
3320                     If where = "elsewhere" Then PdfAddSpot kind, data, pos
3321                     If where = "elsewhere" Or where = "inside a content stream" Then
3322                         unsafe = True
                    Else
3324                         Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")
                    End If
                End If
            End If
        Next node
    Next packet
3330     pdfPhase = "stream scan"
3331     outside = cleaned
3332     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
3333     For Each item In regex.Execute(cleaned)
3334         kind = PdfKind(item.Value)
3335         If Len(kind) > 0 Then
3336             If Len(notes) > 0 Then notes = notes & "; "
3337             notes = notes & "inside a content stream held " & kind
3338             If PdfPlainMetadata(data, item.FirstIndex + 8) Then
3339                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream /Type /Metadata no filter held " & kind & "; decode helper " & scanHelperStatus
            Else
3341                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held " & kind & "; decode helper " & scanHelperStatus
            End If
3343             unsafe = True
        End If
3345         Mid$(outside, item.FirstIndex + 1, Len(item.Value)) = String$(Len(item.Value), ChrW(0))
    Next item
3347     pdfPhase = "outside scan"
3348     kind = PdfKind(outside)
3349     If Len(kind) > 0 Then
3350         If Len(notes) > 0 Then notes = notes & "; "
3351         notes = notes & "elsewhere held " & kind
3352         PdfAddSpot kind, data, PdfKindRegion(outside)
3353         unsafe = True
    End If
3355     PdfPlan = notes
3356     Exit Function
PlanStopped:
    ' The check itself stopped (an error in the step named by pdfPhase): an unexplained hit, held, and the caller still runs the decode helper.
3359     pdfFailure = "the " & pdfPhase & " step stopped with error " & CStr(Err.Number) & " at line " & CStr(Erl) & " (" & CleanError(Err.Description) & ")"
3360     Err.Clear
3361     unsafe = True
3362     If Len(notes) > 0 Then notes = notes & "; "
3363     notes = notes & "elsewhere held an unknown name kind"
3364     pdfSpots = pdfSpots & "an unknown name kind|" & IIf(Len(pdfSpotScope) > 0, pdfSpotScope & ", ", "") & "the " & pdfPhase & " step stopped with error" & vbLf
3365     Resume PlanDone
PlanDone:
3367     PdfPlan = notes
End Function

Private Sub PdfWrite(ByVal path As String, ByVal data As String)
    Dim stream As Object
3372     Set stream = CreateObject("ADODB.Stream")
3373     stream.Type = 2
3374     stream.Charset = "iso-8859-1"
3375     stream.Open
3376     stream.WriteText data
3377     stream.SaveToFile path, 2
3378     stream.Close
End Sub

Private Function PdfStreams(ByVal path As String, ByVal data As String) As String
    Dim fs As Object, tempDir As String, scanFile As String, scriptPath As String, script As String, command As String
    Dim code As Long, decoded As String, cleaned As String, notes As String, kind As String, unsafe As Boolean, where As String, label As Variant, scanPass As Long, scanPath As String
    Dim failureNumber As Long, failureText As String
3385     On Error GoTo Failed
3386     scanTried = True
3387     pdfPhase = "decode helper"
3388     Set fs = CreateObject("Scripting.FileSystemObject")
3389     tempDir = fs.BuildPath(fs.GetSpecialFolder(2), "FixtureScan-" & fs.GetTempName)
3390     If Len(currentFolder) > 0 Then
3391         If LCase$(Left$(fs.GetAbsolutePathName(tempDir), Len(fs.GetAbsolutePathName(currentFolder)) + 1)) = LCase$(fs.GetAbsolutePathName(currentFolder) & "\") Then Err.Raise 5, , "scan temp must be outside the output folder"
    End If
3393     fs.CreateFolder tempDir
3394     scanTempDir = tempDir
3395     scanFile = fs.BuildPath(tempDir, "FixtureScan-decoded.bin")
3396     scriptPath = fs.BuildPath(tempDir, "scan.ps1")
3397     script = script & "param([string]$pdf,[string]$output)" & vbCrLf
3398     script = script & "$ErrorActionPreference='Stop'" & vbCrLf
3399     script = script & "try {" & vbCrLf
3400     script = script & " $bytes=[IO.File]::ReadAllBytes($pdf); $enc=[Text.Encoding]::GetEncoding(28591); $text=$enc.GetString($bytes)" & vbCrLf
3401     script = script & " $sink=New-Object IO.MemoryStream; $metadataSink=New-Object IO.MemoryStream" & vbCrLf
3402     script = script & " foreach($m in [regex]::Matches($text,'\bstream(?:\r\n|\r|\n)')) {" & vbCrLf
3403     script = script & "  $prefix=$text.Substring(0,$m.Index).TrimEnd(); if(!$prefix.EndsWith('>>')) { throw 'dictionary' }" & vbCrLf
3404     script = script & "  $depth=1; $i=$prefix.Length-2" & vbCrLf
3405     script = script & "  while($i -gt 0 -and $depth -gt 0) { $i--; $pair=$prefix.Substring([Math]::Max(0,$i-1),2); if($pair -eq '>>'){$depth++;$i--} elseif($pair -eq '<<'){$depth--;$i--} }" & vbCrLf
3406     script = script & "  if($depth -ne 0){throw 'dictionary'}; $dict=$prefix.Substring($i)" & vbCrLf
3407     script = script & "  $dict=[regex]::Replace($dict,'/[^\x00\t\n\f\r ()<>\[\]{}/%]*',{param($m) [regex]::Replace($m.Value,'#([0-9A-Fa-f]{2})',{param($h) [string][char][Convert]::ToInt32($h.Groups[1].Value,16)})})" & vbCrLf
3408     script = script & "  if([regex]::IsMatch($dict,'/[^\x00\t\n\f\r ()<>\[\]{}/%]*#')){throw 'name'}" & vbCrLf
3409     script = script & "  $len=[regex]::Match($dict,'/Length\s+(\d+)\b(?!\s+\d+\s+R)'); if(!$len.Success){throw 'length'}" & vbCrLf
3410     script = script & "  $start=$m.Index+$m.Length; $size=[int]$len.Groups[1].Value; $end=$text.IndexOf('endstream',$start)" & vbCrLf
3411     script = script & "  if($end -lt ($start+$size)){throw 'length'}; if($text.Substring($start+$size,$end-$start-$size) -notmatch '^(\r\n|\r|\n)?$'){throw 'length'}" & vbCrLf
3412     script = script & "  if($dict -notmatch '/Filter\b'){continue}" & vbCrLf
3413     script = script & "  if($dict -notmatch '/Filter\s*/FlateDecode\b'){throw 'filter'}" & vbCrLf
3414     script = script & "  $pred=[regex]::Match($dict,'/Predictor\s+(\d+)'); if($pred.Success -and [int]$pred.Groups[1].Value -ge 2){throw 'predictor'}" & vbCrLf
3415     script = script & "  if($size -lt 8){throw 'inflate'}" & vbCrLf
3416     script = script & "  $cmf=[int]$bytes[$start]; $flg=[int]$bytes[$start+1]" & vbCrLf
3417     script = script & "  if(($cmf -band 15) -ne 8 -or ($cmf -shr 4) -gt 7 -or (($cmf*256+$flg)%31) -ne 0 -or ($flg -band 32) -ne 0){throw 'zlib'}" & vbCrLf
3418     script = script & "  $input=New-Object IO.MemoryStream(,$bytes[($start+2)..($start+$size-5)])" & vbCrLf
3419     script = script & "  $deflate=New-Object IO.Compression.DeflateStream($input,[IO.Compression.CompressionMode]::Decompress)" & vbCrLf
3420     script = script & "  $decoded=New-Object IO.MemoryStream; $buffer=New-Object byte[] 8192" & vbCrLf
3421     script = script & "  try { while(($n=$deflate.Read($buffer,0,$buffer.Length)) -gt 0){$decoded.Write($buffer,0,$n); if($decoded.Length -gt 4194304){throw 'size'}} } finally {$deflate.Dispose();$input.Dispose()}" & vbCrLf
3422     script = script & "  $raw=$decoded.ToArray(); $decoded.Dispose()" & vbCrLf
3423     script = script & "  [long]$a=1; [long]$b=0; foreach($v in $raw){$a=($a+$v)%65521;$b=($b+$a)%65521}" & vbCrLf
3424     script = script & "  [long]$check=($b*65536+$a); [long]$expected=0; for($j=$start+$size-4;$j -lt $start+$size;$j++){$expected=$expected*256+$bytes[$j]}" & vbCrLf
3425     script = script & "  if($check -ne $expected){throw 'checksum'}" & vbCrLf
3426     script = script & "  $destination=$sink; if($dict -match '/Type\s*/Metadata\b'){$destination=$metadataSink}; $destination.Write($raw,0,$raw.Length); $destination.WriteByte(10); if(($sink.Length+$metadataSink.Length) -gt 4194304){throw 'size'}" & vbCrLf
3427     script = script & " }" & vbCrLf
3428     script = script & " [IO.File]::WriteAllBytes($output,$sink.ToArray()); $sink.Dispose(); [IO.File]::WriteAllBytes($output+'.metadata',$metadataSink.ToArray()); $metadataSink.Dispose()" & vbCrLf
3429     script = script & " [IO.File]::WriteAllText($output+'.status','ok'); exit 0" & vbCrLf
3430     script = script & "} catch { [IO.File]::WriteAllText($output+'.status','held:unreadable'); exit 1 }" & vbCrLf
3431     WriteUtf8 scriptPath, script
    ' Outer PowerShell waits for the hidden helper, checks its exit code, and kills it after 60 s.
3433     command = "$p=Start-Process powershell.exe -WindowStyle Hidden -PassThru -ArgumentList '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File """ & Replace(scriptPath, "'", "''") & """ -pdf """ & Replace(path, "'", "''") & """ -output """ & Replace(scanFile, "'", "''") & """'; if(!$p.WaitForExit(60000)){$p.Kill();exit 124};exit $p.ExitCode"
3434     WriteUtf8 fs.BuildPath(tempDir, "launch.ps1"), command
3435     code = CreateObject("WScript.Shell").Run("powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File " & Chr$(34) & fs.BuildPath(tempDir, "launch.ps1") & Chr$(34), 0, True)
3436     If code = 124 Then
3437         scanHelperStatus = "timeout"
3438         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper timeout"
3439         GoTo Held
    End If
3441     If code <> 0 Then GoTo Held
3442     If Not fs.FileExists(scanFile & ".status") Then GoTo Held
3443     If Trim$(ReadLatin1(scanFile & ".status", 256)) <> "ok" Then GoTo Held
3444     scanHelperStatus = "ok"
3445     For scanPass = 0 To 1
3446         scanPath = scanFile
3447         where = "inside a content stream"
3448         If scanPass = 1 Then
3449             scanPath = scanFile & ".metadata"
3450             where = "in compressed metadata"
        End If
3452         decoded = ReadLatin1(scanPath, 4194304)
3453         pdfSpotScope = "in the decoded " & IIf(scanPass = 1, "metadata", "content streams")
3454         notes = PdfPlan(decoded, cleaned, unsafe)
3455         pdfSpotScope = ""
3456         pdfPhase = "decode helper"
3457         kind = PdfKind(decoded)
3458         If Len(notes) > 0 Or Len(kind) > 0 Then
3459             If Len(kind) = 0 Then
3460                 For Each label In Array("user name", "profile folder", "computer name", "domain", "logon server")
3461                     If InStr(notes, CStr(label)) > 0 Then kind = kind & IIf(Len(kind) > 0, " / ", "") & CStr(label)
                Next label
3463                 If Len(kind) = 0 Then kind = PdfKind(data)
3464                 If Len(kind) = 0 Then kind = "an unknown name kind"
            End If
3466             If Len(PdfStreams) > 0 Then PdfStreams = PdfStreams & "; "
3467             If Len(notes) > 0 Then
3468                 For Each label In Split(notes, "; ")
3469                     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(label) & "; stream /FlateDecode; decode helper ok"
                Next label
3471                 PdfStreams = PdfStreams & notes
            Else
3473                 PdfStreams = PdfStreams & where & " held " & kind
3474                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & where & " held " & kind & "; stream /FlateDecode; decode helper ok"
            End If
        End If
    Next scanPass
ScanCleanup:
3479     On Error Resume Next
3480     Set fs = CreateObject("Scripting.FileSystemObject")
3481     If Len(tempDir) > 0 Then
3482         ScanTempRemove tempDir
    End If
3484     If Err.Number <> 0 Then
3485         PdfStreams = "a compressed part it could not read held an unknown name kind"
3486         Err.Clear
    Else
3488         scanTempDir = ""
    End If
3490     On Error GoTo 0
3491     If failureNumber <> 0 Then Err.Raise failureNumber, "PdfStreams", failureText
3492     Exit Function
Held:
3494     If scanHelperStatus <> "timeout" Then scanHelperStatus = "held:unreadable"
3495     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf stream held; decode helper " & scanHelperStatus
3496     PdfStreams = "a compressed part it could not read held an unknown name kind"
3497     GoTo ScanCleanup
Failed:
3499     failureNumber = Err.Number: failureText = Err.Description
3500     Resume ScanCleanup
End Function

Private Function PdfGuard(ByVal path As String) As String
    Dim data As String, cleaned As String, again As String, notes As String, remaining As String, unsafe As Boolean, hit As Variant
    Dim failureNumber As Long, failureLine As Long, failureText As String
3506     stepLabel = currentIdentity & ": pdf privacy check"
3507     scanHelperStatus = "not run"
3508     scanTried = False
3509     pdfPhase = "read"
3510     pdfSpots = ""
3511     pdfSpotScope = ""
3512     pdfFailure = ""
3513     On Error GoTo Failed
3514     data = ReadLatin1(path, 4194304)
3515     pdfPhase = "check"
3516     notes = PdfPlan(data, cleaned, unsafe)
3517     remaining = PdfStreams(path, data)
3518     PdfLogSpots
3519     If Len(pdfFailure) > 0 Then AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf check stopped: " & pdfFailure & "; decode helper " & scanHelperStatus
3520     If Len(remaining) > 0 Then
3521         If Len(notes) > 0 Then
3522             For Each hit In Split(notes, "; ")
3523                 AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
            Next hit
3525             remaining = notes & "; " & remaining
        End If
3527         PdfGuard = remaining
3528         Exit Function
    End If
3530     If Len(notes) = 0 Then Exit Function
3531     For Each hit In Split(notes, "; ")
3532         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; decode helper " & scanHelperStatus
    Next hit
3534     If unsafe Then
3535         PdfGuard = notes
3536         Exit Function
    End If
3538     pdfPhase = "write"
3539     PdfWrite path, cleaned
3540     data = ReadLatin1(path, 4194304)
3541     If data <> cleaned Then PdfGuard = notes & "; write/read verification failed": Exit Function
3542     remaining = PdfStreams(path, data)
3543     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = remaining: Exit Function
3544     pdfPhase = "re-check"
3545     remaining = PdfPlan(data, again, unsafe)
3546     If Len(remaining) > 0 Then PdfLogSpots: PdfGuard = notes & "; re-check found a hit": Exit Function
3547     For Each hit In Split(notes, "; ")
3548         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & CStr(hit) & "; replaced in place, re-checked clean"
    Next hit
3550     RecordMitigation "pdf-metadata-scrubbed", False, True
3551     Exit Function
Failed:
    ' The check stopped on an error. It says where (the step, the error number and the line), never a name; an unexplained hit stays held, and the decode helper
    ' still runs if it has not (an error before it must not leave a compressed part unread).
3555     failureLine = Erl
3556     failureNumber = Err.Number
3557     failureText = CleanError(Err.Description)
3558     Err.Clear
3559     If Len(notes) = 0 Then notes = "elsewhere held an unknown name kind"
3560     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf elsewhere at the check itself, which stopped in the " & pdfPhase & " step with error " & CStr(failureNumber) & " at line " & CStr(failureLine) & " (" & failureText & "); decode helper " & scanHelperStatus
3561     If Not scanTried And Len(data) > 0 Then
3562         On Error Resume Next
3563         remaining = PdfStreams(path, data)
3564         Err.Clear
3565         On Error GoTo 0
3566         AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf decode helper run after the stop: " & scanHelperStatus
3567         If Len(remaining) > 0 Then notes = notes & "; " & remaining
    End If
3569     PdfLogSpots
3570     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & notes & "; decode helper " & scanHelperStatus
3571     PdfGuard = notes & "; could not be checked or scrubbed"
End Function

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
3577     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
3579     value = CStr(doc.SummaryInfo(field))
3580     If Err.Number <> 0 Then
3581         Err.Clear
3582         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
3584         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
3586         result = NEUTRAL_VALUE
    Else
3588         result = "set by SolidWorks (redacted)"
    End If
3590     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
3595     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
3601     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
3606     For field = 2 To 5
3607         status = SummaryStatus(field)
3608         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
3614     labels = Array("author", "keywords", "comment", "savedby")
3615     For field = 2 To 5
3616         status = rbStatus(field)
3617         If Len(status) = 0 Then status = "not read"
3618         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
3620     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
3626     If launched Then
3627         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
3629         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
3631         note = "user name notice: shown, answer OK"
    End If
3633     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
3638     Set stream = CreateObject("ADODB.Stream")
3639     stream.Type = 2
3640     stream.Charset = charset
3641     stream.Open
3642     stream.LoadFromFile path
3643     text = stream.ReadText
3644     stream.Close
3645     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
3651     Set stream = CreateObject("ADODB.Stream")
3652     stream.Type = 2
3653     stream.Charset = "utf-8"
3654     stream.Open
3655     stream.WriteText text
3656     stream.Position = 0
3657     stream.Type = 1
3658     stream.Position = 3
3659     again = stream.Read
3660     stream.Close
3661     same = (UBound(again) = UBound(bytes))
3662     If same Then
3663         For i = 0 To UBound(bytes)
3664             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
3667     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
3675     Set stream = CreateObject("ADODB.Stream")
3676     stream.Type = 1
3677     stream.Open
3678     stream.LoadFromFile path
3679     size = stream.Size
3680     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
3681     If size = 0 Then
3682         stream.Close
3683         sweepEncoding = "utf-8"
3684         SweepRead = ""
3685         Exit Function
    End If
3687     bytes = stream.Read
3688     stream.Close
3689     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
3690         sweepEncoding = "utf-16-le-bom"
3691         SweepRead = SweepText(path, "unicode")
3692         Exit Function
    End If
3694     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
3695         sweepEncoding = "utf-16-be-bom"
3696         SweepRead = SweepText(path, "unicodeFFFE")
3697         Exit Function
    End If
3699     If size >= 3 Then
3700         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
3701             sweepEncoding = "utf-8-bom"
3702             SweepRead = SweepText(path, "utf-8")
3703             Exit Function
        End If
    End If
3706     For i = 0 To UBound(bytes)
3707         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
3709     text = SweepText(path, "utf-8")
3710     If SweepReencodes(text, bytes) Then
3711         sweepEncoding = "utf-8"
3712         SweepRead = text
3713         Exit Function
    End If
3715     sweepEncoding = "ansi"
3716     channel = FreeFile
3717     Open path For Binary Access Read As #channel
3718     text = Space$(LOF(channel))
3719     Get #channel, , text
3720     Close #channel
3721     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
3727     Select Case sweepEncoding
        Case "utf-8"
3729             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
3731             Set stream = CreateObject("ADODB.Stream")
3732             stream.Type = 2
3733             If sweepEncoding = "utf-16-le-bom" Then
3734                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
3736                 stream.Charset = "unicodeFFFE"
            Else
3738                 stream.Charset = "utf-8"
            End If
3740             stream.Open
3741             stream.WriteText text
3742             stream.SaveToFile path, 2
3743             stream.Close
        Case Else
3745             Set fs = CreateObject("Scripting.FileSystemObject")
3746             If fs.FileExists(path) Then fs.DeleteFile path, True
3747             channel = FreeFile
3748             Open path For Binary Access Write As #channel
3749             Put #channel, , text
3750             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
3757     Set stream = CreateObject("ADODB.Stream")
3758     stream.Type = 2
3759     stream.Charset = "iso-8859-1"
3760     stream.Open
3761     stream.LoadFromFile path
3762     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
3763     text = stream.ReadText
3764     stream.Close
3765     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
3771     Set stream = CreateObject("ADODB.Stream")
3772     stream.Type = 2
3773     stream.Charset = charset
3774     stream.Open
3775     stream.WriteText text
3776     stream.Position = 0
3777     stream.Type = 1
3778     If charset = "utf-8" Then skip = 3
3779     If charset = "unicode" Then skip = 2
3780     stream.Position = skip
3781     If stream.Size > skip Then
3782         bytes = stream.Read
3783         For i = 0 To UBound(bytes)
3784             result = result & ChrW(bytes(i))
        Next i
    End If
3787     stream.Close
3788     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
3794     ok = True
3795     For i = 1 To Len(text)
3796         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
3798     If ok Then
3799         For i = 1 To Len(text)
3800             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
3803     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
3809     For code = 65 To 90
3810         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
3812     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
3820     unit = 1
3821     If wide Then unit = 2
3822     If Len(needle) > 0 Then
3823         pos = InStr(1, data, needle, vbBinaryCompare)
3824         Do While pos > 0 And Not found
3825             before = ""
3826             after = ""
3827             If pos > unit Then before = Mid$(data, pos - unit, 1)
3828             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
3829             If word Then
3830                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
3832                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
3834             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
3837     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
3845     data = AsciiLower(ReadLatin1(path, 4194304))
3846     words(0) = EnvText("USERNAME")
3847     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
3848     words(2) = EnvText("COMPUTERNAME")
3849     words(3) = EnvText("USERDOMAIN")
3850     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
3851     For k = 0 To 4
3852         word = words(k)
3853         If Len(word) > 0 Then
3854             isWord = NameInsideComponents(LCase$(word))
3855             forms(0) = word
3856             forms(1) = LCase$(word)
3857             forms(2) = UCase$(word)
3858             For f = 0 To 2
3859                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
3860                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
3861                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
3862                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
3864                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
3869     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3874     For attempt = 1 To 3
3875         If Not done Then
3876             On Error Resume Next
3877             Err.Clear
3878             If fs.FileExists(path) Then fs.DeleteFile path, True
3879             done = (Err.Number = 0 And Not fs.FileExists(path))
3880             Err.Clear
3881             On Error GoTo 0
        End If
    Next attempt
3884     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3889     For attempt = 1 To 3
3890         If Not done Then
3891             On Error Resume Next
3892             Err.Clear
3893             fs.CreateTextFile(path, True).Close
3894             done = (Err.Number = 0)
3895             Err.Clear
3896             On Error GoTo 0
        End If
    Next attempt
3899     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
3903     If Len(notes) > 0 Then notes = notes & " | "
3904     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
3913     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
3914     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
3915     why = "stray file, name found"
3916     On Error Resume Next
3917     hit = StrayHasNeedle(path)
3918     If Err.Number <> 0 Then
3919         hit = True
3920         why = "stray file, unreadable"
3921         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
3923     Err.Clear
3924     On Error GoTo 0
3925     If Not hit Then Exit Sub
3926     If SweepDelete(fs, path) Then
3927         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
3929         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
3931         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3932         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
3940     fileName = fs.GetFileName(path)
3941     ext = LCase$(fs.GetExtensionName(path))
3942     If LCase$(Left$(fileName, 12)) = "fixturescan-" Then
3943         privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
3944         SweepNote notes, "zip refused: scan temp in output folder"
3945         Exit Sub
    End If
3947     If InStr(", " & privateStuck & ", ", ", " & fileName & ", ") > 0 Then Exit Sub
3948     If ext = "pdf" Then
3949         If Not nameHolds Is Nothing Then
3950             If nameHolds.Exists(fileName) Then
3951                 If Not namesAllowed Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
3952                 Exit Sub
            End If
        End If
    End If
3956     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
3957         If Not SweepDelete(fs, path) Then
3958             If SweepTruncate(fs, path) Then
3959                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
3961                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
3964         Exit Sub
    End If
3966     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
3967         SweepStray fs, path, fileName, ext, notes
3968         Exit Sub
    End If
3970     For attempt = 1 To 3
3971         If Not done Then
3972             On Error Resume Next
3973             Err.Clear
3974             text = SweepRead(path)
3975             If Err.Number = 0 Then
3976                 cleaned = PrivacyScrub(text)
3977                 If cleaned <> text Then SweepWrite path, cleaned
            End If
3979             done = (Err.Number = 0)
3980             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
3981             Err.Clear
3982             On Error GoTo 0
        End If
    Next attempt
3985     If done Then Exit Sub
3986     reason = "unreadable"
3987     If capped Then reason = "too large to check (over 4 MB)"
3988     sweepEmptiedCount = sweepEmptiedCount + 1
3989     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
3990     sweepEmptied = sweepEmptied & fileName
3991     If SweepTruncate(fs, path) Then
3992         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
3994         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
3996         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3997         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
4003     sweepListFailed = True
4004     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
4005     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
4010     On Error Resume Next
4011     Err.Clear
4012     Set here = fs.GetFolder(dirPath)
4013     If Err.Number = 0 Then Set children = here.Files
4014     If Err.Number = 0 Then
4015         For Each item In children
4016             list = list & item.Path & vbLf
        Next item
    End If
4019     If Err.Number <> 0 Then SweepListFailure dirPath, notes
4020     entries = Split(list, vbLf)
4021     For i = 0 To UBound(entries)
4022         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
4024     list = ""
4025     If Not here Is Nothing Then Set children = here.SubFolders
4026     If Err.Number = 0 And Not here Is Nothing Then
4027         For Each item In children
4028             list = list & item.Path & vbLf
        Next item
    End If
4031     If Err.Number <> 0 Then SweepListFailure dirPath, notes
4032     entries = Split(list, vbLf)
4033     For i = 0 To UBound(entries)
4034         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
4041     Set fs = CreateObject("Scripting.FileSystemObject")
4042     SweepFolder fs, folder, notes
4043     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
4044     If sweepAnsiSkipped Then
4045         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
4046         sweepAnsiSkipped = False
    End If
4048     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
4056     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
4058     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
4060     doc.SummaryInfo(4) = ""
4061     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
4063     doc.SummaryInfo(5) = NEUTRAL_VALUE
4064     Err.Clear
4065     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
4067     Set manager = doc.Extension.CustomPropertyManager("")
4068     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
4070         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
4072         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
4075     configs = doc.GetConfigurationNames()
4076     If Not IsEmpty(configs) Then
4077         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
4079             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
4080             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
4082                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
4084                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
4092     text = Replace(text, "\", "\\")
4093     text = Replace(text, Chr$(34), "\" & Chr$(34))
4094     text = Replace(text, vbCr, "\r")
4095     text = Replace(text, vbLf, "\n")
4096     text = Replace(text, vbTab, "\t")
4097     For code = 0 To 31
4098         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
4100     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
4105     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
4106     Set regex = CreateObject("VBScript.RegExp")
4107     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
4111     text = PrivacyScrub(text)
4112     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
4113     text = regex.Replace(text, "<path>")
4114     regex.Pattern = "\\\\[^\s""']+"
4115     text = regex.Replace(text, "<path>")
4116     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
4117     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
4122     Set stream = CreateObject("ADODB.Stream")
4123     stream.Type = 2
4124     stream.Charset = "utf-8"
4125     stream.Open
4126     stream.WriteText text
4127     stream.Position = 0
4128     stream.Type = 1
4129     stream.Position = 3
4130     Set binaryStream = CreateObject("ADODB.Stream")
4131     binaryStream.Type = 1
4132     binaryStream.Open
4133     stream.CopyTo binaryStream
4134     binaryStream.SaveToFile path, 2
4135     binaryStream.Close
4136     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
4142     If Not replayingPicks Then RememberPick entity, appendSelection, mark
4143     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
4145     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
4147     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
4150     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
4152     If TypeOf entity Is SldWorks.SketchSegment Then
4153         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
4155         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
4157         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
4161         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
4162         selected = TryTopologySelect(topology, appendSelection, data)
4163         afterSelect = before
4164         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
4166             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
4167             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
4168             If Select4Grew(appendSelection, before, afterSelect) Then
4169                 RecordMitigation "select4-false-but-selected", True
4170                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
4171                 selected = True
            End If
        End If
4174         If Not selected Then
4175             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
4177             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
4178                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
4180             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
4187     If Not appendSelection Then pickCount = 0
4188     If pickCount < 0 Then Exit Sub
4189     If pickCount > 3 Then
4190         pickCount = -1
4191         Exit Sub
    End If
4193     Set pickEntities(pickCount) = entity
4194     pickAppends(pickCount) = appendSelection
4195     pickMarks(pickCount) = mark
4196     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
4202     If appendSelection Then
4203         Select4Grew = (after = before + 1)
    Else
4205         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
4214     If Not appendSelection Then Exit Function
4215     RecordMitigation "multiselect2-append-count", True
4216     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
4217     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
4218     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
4219     If after <> before + 1 Then Exit Function
4220     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
4221     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
4227     If Not IsArray(matrix) Then Exit Function
4228     first = LBound(matrix)
4229     If UBound(matrix) - first < 12 Then Exit Function
4230     For i = 0 To 12
4231         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
4233     For i = 0 To 2
4234         For j = 0 To 2
4235             dot = 0#
4236             For k = 0 To 2
4237                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
4239             expected = 0#
4240             If i = j Then expected = 1#
4241             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
4244     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
4250     first = LBound(matrix)
4251     scaleFactor = CDbl(matrix(first + 12))
4252     For j = 0 To 2
4253         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
4255     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
4260     For i = LBound(values) To UBound(values)
4261         If i > LBound(values) Then text = text & ","
4262         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
4264     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
4268     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
4278     matrix = view.ModelToViewTransform.ArrayData
4279     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
4280     first = LBound(matrix)
4281     For i = 0 To 5
4282         ones = 0
4283         zeros = 0
4284         For j = 0 To 2
4285             If i < 3 Then
4286                 value = CDbl(matrix(first + 3 * i + j))
            Else
4288                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
4290             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
4291             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
4293         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
4295     For i = 0 To 2
4296         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
4303     first = LBound(matrix)
4304     For j = 0 To 2
4305         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
4307     For i = 0 To 2
4308         For j = 0 To 2
4309             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4312     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
4318     first = LBound(matrix)
4319     For i = 0 To 2
4320         For j = 0 To 2
4321             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
4324     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
4328     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
4336     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
4341     For i = 0 To 2
4342         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
4344     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
4350     stored = record(key)
4351     If convert = 0 Then
4352         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
4354         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
4361     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
4363         Set curve = entity.GetCurve()
4364         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
4366             If curve.IsLine() Then
4367                 Set record = CreateObject("Scripting.Dictionary")
4368                 record("kind") = "line"
4369                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
4371                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
4373                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
4375                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
4378                 parameters = curve.CircleParams
4379                 Set record = CreateObject("Scripting.Dictionary")
4380                 record("kind") = "circle"
4381                 Set record("entity") = entity
4382                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
4384                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
4385                 record("radius") = CDbl(parameters(6))
4386                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
4388                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function TransformPoint(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' A point through IMathTransform.ArrayData (row-vector convention): (p x R) * scale + translation.
4396     TransformPoint = MatrixPoint(matrix, CDbl(point(0)), CDbl(point(1)), CDbl(point(2)))
End Function

Private Function TransformDirection(ByVal matrix As Variant, ByVal v As Variant) As Variant
    ' A direction (a circle's axis) through the rotation only.
    Dim first As Long, j As Long, result(2) As Double
4402     first = LBound(matrix)
4403     For j = 0 To 2
4404         result(j) = CDbl(v(0)) * CDbl(matrix(first + j)) + CDbl(v(1)) * CDbl(matrix(first + 3 + j)) + CDbl(v(2)) * CDbl(matrix(first + 6 + j))
    Next j
4406     TransformDirection = Array(result(0), result(1), result(2))
End Function

Private Function TransformIsIdentity(ByVal matrix As Variant) As Boolean
    Dim first As Long, i As Long, expected As Double
4411     first = LBound(matrix)
4412     For i = 0 To 12
4413         expected = 0#
4414         If i = 0 Or i = 4 Or i = 8 Or i = 12 Then expected = 1#
4415         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then Exit Function
    Next i
4417     TransformIsIdentity = True
End Function

Private Function TransformText(ByVal matrix As Variant) As String
    ' The translation in mm (and a note when the transform also turns or scales): the frame an edge list was read in, as logged.
    Dim first As Long, i As Long, expected As Double, turned As Boolean
4423     first = LBound(matrix)
4424     For i = 0 To 8
4425         expected = 0#
4426         If i = 0 Or i = 4 Or i = 8 Then expected = 1#
4427         If Abs(CDbl(matrix(first + i)) - expected) > 0.000000001 Then turned = True
    Next i
4429     If Abs(CDbl(matrix(first + 12)) - 1#) > 0.000000001 Then turned = True
4430     TransformText = "(" & NumberList(Array(Round(CDbl(matrix(first + 9)) * 1000#, 6), Round(CDbl(matrix(first + 10)) * 1000#, 6), Round(CDbl(matrix(first + 11)) * 1000#, 6))) & ") mm" & IIf(turned, ", rotated or scaled", "")
End Function

Private Function ComponentTransform(ByVal component As Object) As Variant
    ' The component's real transform (IComponent2.Transform2, else GetTotalTransform(True)) as ArrayData, or Empty when neither reads or it is not a rotation.
    Dim data As Variant
4436     On Error Resume Next
    stepLabel = currentIdentity & ": ComponentTransform ArrayData"
4438     data = component.Transform2.ArrayData
4439     If Err.Number <> 0 Or Not IsArray(data) Then
4440         Err.Clear
4441         data = Empty
    stepLabel = currentIdentity & ": ComponentTransform GetTotalTransform"
4443         data = component.GetTotalTransform(True).ArrayData
    End If
4445     If Err.Number <> 0 Then
4446         Err.Clear
4447         data = Empty
    End If
4449     On Error GoTo 0
4450     If Not IsArray(data) Then Exit Function
4451     If Not MatrixUsable(data) Then Exit Function
4452     ComponentTransform = data
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal matrix As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once taken through `matrix`?
    Dim record As Object
4458     For Each record In mine
4459         If Not InsideBox(TransformPoint(matrix, record("p0")), box(1), box(2)) Then Exit Function
4460         If record("kind") = "line" Then
4461             If Not InsideBox(TransformPoint(matrix, record("p1")), box(1), box(2)) Then Exit Function
        End If
    Next record
4464     ComponentFits = True
End Function

Private Sub AddSilhouetteRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The straight silhouette edges (the side outline of a cylinder seen across its axis is one, not a model edge) of the entities
    ' IView.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge) answers, as line records marked silhouette. These are ISilhouetteEdge, not IEdge:
    ' GetCurve, GetStartPoint and GetEndPoint (an IMathPoint, read through ArrayData), and no vertices. An entity that cannot be read is counted and logged once.
    Dim entity As Variant, curve As Object, record As Object, isLine As Boolean, p0 As Variant, p1 As Variant, unreadable As Long, lastError As Long
4472     For Each entity In raw
4473         isLine = False
4474         On Error Resume Next
    stepLabel = currentIdentity & ": AddSilhouetteRecords GetCurve"
4476         Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": AddSilhouetteRecords IsLine"
4478         If Not curve Is Nothing Then isLine = curve.IsLine()
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
4480         p0 = entity.GetStartPoint().ArrayData
    stepLabel = currentIdentity & ": AddSilhouetteRecords ArrayData"
4482         p1 = entity.GetEndPoint().ArrayData
4483         If Err.Number <> 0 Then
4484             unreadable = unreadable + 1
4485             lastError = Err.Number
4486             isLine = False
        End If
4488         Err.Clear
4489         On Error GoTo 0
4490         If isLine Then
4491             Set record = CreateObject("Scripting.Dictionary")
4492             record("kind") = "line"
4493             Set record("entity") = entity
4494             record("p0") = Array(CDbl(p0(LBound(p0))), CDbl(p0(LBound(p0) + 1)), CDbl(p0(LBound(p0) + 2)))
4495             record("p1") = Array(CDbl(p1(LBound(p1))), CDbl(p1(LBound(p1) + 1)), CDbl(p1(LBound(p1) + 2)))
4496             record("silhouette") = True
    stepLabel = currentIdentity & ": AddSilhouetteRecords Add"
4498             found.Add record
        End If
    Next entity
4501     If unreadable > 0 Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & CStr(unreadable) & " silhouette edge" & IIf(unreadable = 1, "", "s") & " could not be read (ISilhouetteEdge GetCurve, GetStartPoint or GetEndPoint raised error " & CStr(lastError) & ")"
End Sub

Private Function AssemblyOwnPrefix(ByVal prefix As String, ByVal own As String) As Boolean
    Dim tail As String, i As Long
4506     If Len(own) = 0 Then Exit Function
4507     If StrComp(prefix, own, vbTextCompare) = 0 Then AssemblyOwnPrefix = True: Exit Function
4508     If StrComp(Left$(prefix, Len(own) + 1), own & "-", vbTextCompare) <> 0 Then Exit Function
4509     tail = Mid$(prefix, Len(own) + 2)
4510     If Len(tail) = 0 Then Exit Function
4511     For i = 1 To Len(tail)
4512         If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Exit Function
    Next i
4514     AssemblyOwnPrefix = True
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
4527     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
4529     shown = view.GetVisibleComponents()
4530     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
4532     For Each component In shown
4533         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
4535         shownNames = shownNames & CStr(component.Name2)
4536         shownCount = shownCount + 1
    Next component
4538     If Not silhouettes Then AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
4539     seen = ","
4540     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
4542         label = CStr(component.Name2)
4543         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
        ' Only a prefix that is exactly the assembly's own name is removed: a component under any other prefix (sub-1/pin-1) is not top-level and never matches.
4545         If InStr(label, "/") > 0 Then
4546             If AssemblyOwnPrefix(Left$(label, InStr(label, "/") - 1), assemblyName) And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)
        End If
4548         size = Len(label)
4549         Do While size > 0
4550             If Mid$(label, size, 1) Like "#" Then
4551                 size = size - 1
            Else
4553                 Exit Do
            End If
        Loop
4556         If size > 0 And size < Len(label) Then
4557             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
4559         which = -1
4560         For k = 0 To UBound(components)
4561             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
4563         If which >= 0 Then
4564             box = components(which)
4565             label = CStr(components(which)(0))
4566             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
4568             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
4569             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
4570             Set mine = New Collection
4571             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
4573             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
4574             real = ComponentTransform(component)
4575             planSource = "component transform "
4576             If IsArray(real) Then
4577                 planned = real
            Else
4579                 planSource = "planned placement "
4580                 planned = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, CDbl(box(3)(0)), CDbl(box(3)(1)), CDbl(box(3)(2)), 1#)
            End If
4582             moved = False
4583             matrix = Empty
4584             If Not TransformIsIdentity(planned) Then
4585                 If ComponentFits(mine, box, planned) Then
4586                     matrix = planned
4587                     moved = True
4588                     frameText = planSource & TransformText(planned)
                End If
            End If
4591             If Not IsArray(matrix) Then
4592                 matrix = Array(1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#, 0#, 0#, 0#, 1#)
4593                 frameText = "identity"
4594                 If Not TransformIsIdentity(planned) Then frameText = "identity (the " & planSource & TransformText(planned) & " did not bring the points into the box)"
4595                 If Not ComponentFits(mine, box, matrix) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
4597             If moved Then
4598                 RecordMitigation "drawing-assembly-edges-part-space", True, True
4599                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
4601             Set outlines = New Collection
4602             If silhouettes Then
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
4604                 rawOutlines = view.GetVisibleEntities2(component, swViewEntityType_SilhouetteEdge)
4605                 If IsArray(rawOutlines) Then
4606                     Set outline = New Collection
4607                     AddSilhouetteRecords outline, rawOutlines
4608                     For Each record In outline
4609                         Set one = New Collection
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
4611                         one.Add record
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
4613                         If ComponentFits(one, box, matrix) Then outlines.Add record
                    Next record
                End If
            End If
4617             For Each record In outlines
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
4619                 mine.Add record
            Next record
4621             For Each record In mine
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
4623                 record("askedComponent") = CStr(component.Name2)
4624                 record("edgeCount") = UBound(raw) - LBound(raw) + 1
4625                 record("edgeFrame") = frameText
4626                 record("p0") = TransformPoint(matrix, record("p0"))
4627                 If record("kind") = "line" Then record("p1") = TransformPoint(matrix, record("p1"))
4628                 If record("kind") = "circle" Then
4629                     axis = TransformDirection(matrix, record("axis"))
4630                     record("axis") = axis
4631                     record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(axis(0)), CDbl(axis(1)), CDbl(axis(2)), CDbl(record("raw")(6)))
                End If
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
4634                 found.Add record
            Next record
        End If
    Next component
4638     For k = 0 To UBound(components)
4639         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingMissPoint(ByVal point As Variant) As String
4644     DrawingMissPoint = NumberList(Array(CDbl(point(0)) * 1000#, CDbl(point(1)) * 1000#, CDbl(point(2)) * 1000#))
End Function

Private Function DrawingMiss(ByVal view As Object, ByVal records As Collection, ByVal valueMm As Double) As String
    Dim record As Object, counts As Object, outlineTotal As Object, outlineSeen As Object, text As String, component As String, sampled As Long, isOutline As Boolean
4649     Set counts = CreateObject("Scripting.Dictionary")
4650     Set outlineTotal = CreateObject("Scripting.Dictionary")
4651     Set outlineSeen = CreateObject("Scripting.Dictionary")
4652     For Each record In records
    stepLabel = currentIdentity & ": DrawingMiss Exists"
4654         If record.Exists("silhouette") Then
4655             component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
4657             If Not outlineTotal.Exists(component) Then outlineTotal(component) = 0
4658             outlineTotal(component) = outlineTotal(component) + 1
        End If
    Next record
    stepLabel = currentIdentity & ": DrawingMiss GetName2"
4662     text = "drawing: miss " & NumberList(Array(valueMm)) & ": " & view.GetName2()
4663     For Each record In records
4664         component = record("askedComponent")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
4666         isOutline = record.Exists("silhouette")
    stepLabel = currentIdentity & ": DrawingMiss Exists"
4668         If Not counts.Exists(component) Then
4669             counts(component) = 0
4670             text = text & "; (" & component & ") " & CStr(record("edgeCount")) & " edges, frame " & record("edgeFrame") & ": "
        End If
    stepLabel = currentIdentity & ": DrawingMiss Exists"
4673         If isOutline And Not outlineSeen.Exists(component) Then
4674             outlineSeen(component) = 0
4675             text = text & "; " & CStr(outlineTotal(component)) & " silhouette edges: "
        End If
4677         If sampled < 8 Then
4678             sampled = sampled + 1
4679             If isOutline Then
4680                 If outlineSeen(component) > 0 Then text = text & "; "
            ElseIf counts(component) > 0 Then
4682                 text = text & "; "
            End If
4684             text = text & DrawingMissPoint(record("model0"))
4685             If record("kind") = "line" Then text = text & "-" & DrawingMissPoint(record("model1"))
        End If
4687         If isOutline Then
4688             outlineSeen(component) = outlineSeen(component) + 1
        Else
4690             counts(component) = counts(component) + 1
        End If
    Next record
4693     DrawingMiss = text
End Function

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String, Optional ByVal components As Variant, Optional ByVal assemblyName As String, Optional ByVal silhouettes As Boolean = False) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails. An assembly's view is read component by component (AddAssemblyEdges).
    ' silhouettes: the straight silhouette edges of the view (a cylinder's side outline across its axis) are read too, as line records marked silhouette.
    Dim matrix As Variant, raw As Variant, rawOutlines As Variant, found As Collection, record As Object
    Dim convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
4704     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
4706     matrix = view.ModelToViewTransform.ArrayData
4707     drop = ViewDrop(view)
4708     Set found = New Collection
4709     If IsArray(components) Then
4710         AddAssemblyEdges view, components, found, assemblyName, silhouettes
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
4713         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
4714         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
4715         AddEdgeRecords found, raw
4716         If silhouettes Then
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
4718             rawOutlines = view.GetVisibleEntities2(Nothing, swViewEntityType_SilhouetteEdge)
4719             If IsArray(rawOutlines) Then AddSilhouetteRecords found, rawOutlines
        End If
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
4723     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
4724     chosen = -1
4725     For convert = 0 To 1
4726         ok = True
4727         For Each record In found
4728             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
4729             If record("kind") = "line" Then
4730                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
4733         If ok Then
4734             chosen = convert
4735             Exit For
        End If
    Next convert
4738     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
4739     spaceName = IIf(chosen = 0, "model", "view")
4740     For Each record In found
4741         record("model0") = RecordPoint(record, "p0", chosen, matrix)
4742         If record("kind") = "line" Then record("model1") = RecordPoint(record, "p1", chosen, matrix)
    stepLabel = currentIdentity & ": DrawingEdges Exists"
4744         If Not record.Exists("edgeCount") Then
4745             record("edgeCount") = UBound(raw) - LBound(raw) + 1
4746             record("edgeFrame") = IIf(chosen = 0, "identity", "view inverse")
4747             record("askedComponent") = ""
        End If
4749         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
4750         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
4751         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
4754             axis = record("axis")
4755             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
4757             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
4758             If Abs(size - 1#) > 0.000001 Then
4759                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
4761                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
4763                 record("faceOn") = 0
            Else
4765                 record("faceOn") = -1
            End If
4767             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
4770     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
4776     For Each record In records
4777         If record("kind") = "line" Then
4778             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
4779                 Set PlanSingle = record
4780                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
4789     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
4791     For Each key In record.Keys
4792         If IsObject(record(key)) Then
4793             Set copy(key) = record(key)
        Else
4795             copy(key) = record(key)
        End If
    Next key
4798     copy("rung") = rung
4799     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
4805     For Each record In records
4806         If record("kind") = "circle" Then
4807             If record("faceOn") = 1 Then
4808                 centre = record("a")
4809                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
4811                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
4812                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
4822     For Each record In records
4823         If record("kind") = "line" Then
4824             a = record("a")
4825             b = record("b")
4826             runX = b(0) - a(0)
4827             runY = b(1) - a(1)
4828             size = Sqr(runX * runX + runY * runY)
4829             If size > 0.000000001 Then
4830                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
4831                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
4832                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
4833                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
4834                         Set PlanLine = record
4835                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
4846     For Each record In records
4847         If record("kind") = "circle" Then
4848             If NearFlat(record("a"), point) Then
4849                 Set PlanReference = record
4850                 Exit Function
            End If
        End If
    Next record
4854     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
4861     For Each record In records
4862         If record("kind") = "circle" Then
4863             If record("faceOn") = 0 Then
4864                 centre = record("a")
4865                 axisFlat = record("flatAxis")
4866                 runX = point(0) - centre(0)
4867                 runY = point(1) - centre(1)
4868                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
4870                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
4871                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
4882     dx = second(0) - first(0)
4883     dy = second(1) - first(1)
4884     length = Sqr(dx * dx + dy * dy)
4885     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
4886     Set lineRecord = PlanSingle(records, first, second)
4887     If Not lineRecord Is Nothing Then
4888         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4890         DimensionPlan.Add lineRecord
4891         Exit Function
    End If
4893     Set one = PlanReference(records, first, dx / length, dy / length)
4894     Set two = PlanReference(records, second, dx / length, dy / length)
4895     If Not one Is Nothing And Not two Is Nothing Then
4896         If Not one Is two Then
4897             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4899             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4901             DimensionPlan.Add two
4902             Exit Function
        End If
    End If
4905     Set lineRecord = PlanDiameter(records, first, second, length)
4906     If Not lineRecord Is Nothing Then
4907         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4909         DimensionPlan.Add lineRecord
4910         Exit Function
    End If
4912     Set one = PlanRim(records, first, dx / length, dy / length)
4913     Set two = PlanRim(records, second, dx / length, dy / length)
4914     If one Is Nothing And two Is Nothing Then Exit Function
4915     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
4916     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
4917     If one Is Nothing Or two Is Nothing Then Exit Function
4918     If one("entity") Is two("entity") Then Exit Function
4919     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4921     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4923     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
4927     On Error GoTo Failed
4928     Pick entity, appendSelection, 0
4929     TryPick = True
4930     Exit Function
Failed:
4932     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String, picked As Boolean
4938     For Each record In plan
4939         If Len(kinds) > 0 Then kinds = kinds & "+"
4940         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
4943     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
4945     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4947     doc.ClearSelection2 True
4948     Set pickView = view
4949     i = 0
4950     For Each record In plan
4951         picked = False
    stepLabel = currentIdentity & ": AddDrawingDimension Exists"
4953         If Not record.Exists("silhouette") Then picked = TryPick(record("entity"), i > 0)
4954         If Not picked Then
4955             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
4957             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
4958             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
4960         i = i + 1
    Next record
4962     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
4964     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
4966     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
4968     Set display = doc.AddDimension2(textX, textY, 0#)
4969     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
4971     Set dimensionValue = display.GetDimension2(0)
4972     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
4974     measured = dimensionValue.SystemValue / 0.001
4975     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4977     doc.ClearSelection2 True
4978     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
4984     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
4986     Set view = drawingInterface.GetFirstView()
4987     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
4989         Set display = view.GetFirstDisplayDimension5()
4990         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
4992             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
4993             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
4995             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
4997             If seen.Exists(key) Then
4998                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
5001                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
5004             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
5007         Set view = view.GetNextView()
    Loop
5009     For i = LBound(expected) To UBound(expected)
5010         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
5012         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
5013         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
5015             seen.Remove key
        Else
5017             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
5021     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
5022     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
5029     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
5031     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
5032     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
5034     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
5035     If Err.Number = 0 Then SaveFile path
5036     failureNumber = Err.Number
5037     failure = Err.Description
5038     failingStep = stepLabel
5039     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
5041     app.SetUserPreferenceIntegerValue swDxfVersion, previous
5042     stepLabel = failingStep
5043     On Error GoTo 0
5044     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
5045     stepLabel = currentIdentity & ": DXF file check"
5046     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
5048     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
5050     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
5052     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
