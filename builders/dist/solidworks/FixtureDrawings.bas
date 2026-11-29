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
123     On Error GoTo Fatal
124     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
127     target = PackageOutputRoot()
128     finalMessage = PersonalPathReason(target)
129     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
131     Set app = Application.SldWorks
132     Set fs = CreateObject("Scripting.FileSystemObject")
133     runFolder = PackageNewestRun(target)
134     If Not IsUnattended() Then
135         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
137     runFolder = Trim$(runFolder)
138     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
139         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
141     If Len(runFolder) = 0 Then
142         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
143         Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
146     finalMessage = PackageRunFolderReason(runFolder)
147     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
149     If Not fs.FolderExists(runFolder) Then
150         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
151         GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
154     chosenFolder = runFolder
155     hideNames = (Len(PersonalWhy(chosenFolder, True)) > 0)
156     runFolder = PackageDescend(chosenFolder, descendNote, hideNames)
157     If Len(descendNote) > 0 Then
158         finalMessage = PackageRunFolderReason(runFolder)
159         If Len(finalMessage) > 0 Then GoTo Cleanup
        ' A personal run: no folder name in the log.
161         If Not hideNames Then
162             If Len(PersonalWhy(runFolder, True)) > 0 Then runFolder = PackageDescend(chosenFolder, descendNote, True)
        End If
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
167     finalMessage = PackageRunFolderNotice(runFolder, personalNote)
168     If Len(finalMessage) > 0 Then GoTo Cleanup
169     finalMessage = PackageTemplateRefusal()
170     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
172     noticeNote = NoticeStep(False)
173     If Len(noticeNote) = 0 Then
174         finalMessage = "Canceled at the user name notice. Nothing was drawn."
175         GoTo Cleanup
    End If
177     For i = 2 To 5
178         rbStatus(i) = ""
    Next i
180     sweepEmptied = ""
181     privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
182     Set nameHolds = CreateObject("Scripting.Dictionary")
183     Set nameFound = CreateObject("Scripting.Dictionary")
184     namesAllowed = False
185     privateKept = False
186     privateCount = 0
187     privateIds = ""
188     privateStuck = ""
189     sweepEmptiedCount = 0
190     sweepListFailed = False
191     sweepAnsiSkipped = False
192     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
194     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
195     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
197     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
199     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
200     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
202     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
204     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
205     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
207     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
209     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
210     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
212     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
214     revision = app.RevisionNumber()
215     pieces = Split(revision, ".")
216     swMajor = CLng(pieces(0))
217     version = CStr(CLng(pieces(0)) + 1992)
218     build = "0"
219     If UBound(pieces) > 0 Then
220         build = pieces(1)
221         For i = 2 To UBound(pieces)
222             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
226     EnsureFolder fs, target
227     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
229     folder = fs.BuildPath(target, outName)
230     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
232     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
233         attempt = attempt + 1
234         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
236         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
239     fs.CreateFolder folder
240     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
242     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
244     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & IIf(Len(personalNote) > 0, "(personal, name not logged)", fs.GetFileName(runFolder)) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
245     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
246     If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
247     If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
248     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
249     For i = 0 To PackageCount() - 1
250         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
253     NameFinish folder
254     If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
255     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
257     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
258     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
259     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
261     swept = True
262     sweepNotes = PrivacySweep(folder)
263     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
264     zipMade = False
265     If Not sweepListFailed And Len(privateStuck) = 0 Then zipMade = MakeZip(folder)        ' a folder that could not be checked, or that still holds a private file, is never zipped
266     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
268     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
269     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
270     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
272     AppendLog folder, "setup", "finish", 0, 0, finishText
273     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
276     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
277     On Error Resume Next
278     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
279     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
280     Resume Cleanup
Cleanup:
282     On Error Resume Next
283     Err.Clear
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
285     If Len(folder) > 0 And Not swept Then
286         swept = True
287         sweepNotes = PrivacySweep(folder)
288         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
290     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
292     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
293     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
294     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
296     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
297     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
298     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
300     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
301     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
302     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
304     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
305     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
306     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
308     If Len(finalMessage) > 0 Then
309         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
311         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
313             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
316             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
318         Err.Clear
319         MsgBox PrivacyScrub(finishText), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
327     rootFolder = OUTPUT_FOLDER
328     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
329     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
330     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
336     If Not DriveRooted(runFolder) Then
337         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
345     note = ""
346     why = PersonalWhy(runFolder, True)
347     If Len(why) = 0 Then Exit Function
348     If IsUnattended() Then
349         note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
351         note = "run folder: personal (" & why & "); drawing anyway on OK"
352         Exit Function
    Else
354         note = "run folder: personal (" & why & "); cancelled"
    End If
356     PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
361     PackageCheckScope = "output folder and run folder"
362     If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageModelName() As String
    ' The assembly's own name (its file name without the extension): the one prefix a component name may carry and still be top-level.
    Dim fs As Object
368     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageModelName GetBaseName"
370     PackageModelName = fs.GetBaseName(packagePart)
End Function

Private Function PackageModelFiles() As Variant
    ' The model file names the drawings need, one each (a model two drawings share counts once).
    Dim names() As String, total As Long, i As Long, k As Long, fileName As String, seen As Boolean
376     ReDim names(0 To PackageCount() - 1)
377     For i = 0 To PackageCount() - 1
378         fileName = PackageModel(i) & PackageExtension(i)
379         seen = False
380         For k = 0 To total - 1
381             If names(k) = fileName Then seen = True
        Next k
383         If Not seen Then
384             names(total) = fileName
385             total = total + 1
        End If
    Next i
388     ReDim Preserve names(0 To total - 1)
389     PackageModelFiles = names
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, names As Variant, i As Long
395     Set fs = CreateObject("Scripting.FileSystemObject")
396     names = PackageModelFiles()
397     For i = 0 To UBound(names)
    stepLabel = currentIdentity & ": PackageHeldCount FileExists"
399         If fs.FileExists(folderPath & "\" & CStr(names(i))) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String, ByVal hide As Boolean) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String, shownOwn As String, shownInner As String
408     note = ""
409     PackageDescend = runFolder
410     If PackageHeldCount(runFolder) > 0 Then Exit Function
411     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageDescend GetFileName"
413     ownName = fs.GetFileName(runFolder)
    stepLabel = currentIdentity & ": PackageDescend GetFolder"
415     For Each child In fs.GetFolder(runFolder).SubFolders
        ' A junction or symbolic link (a reparse point) is never descended into.
    stepLabel = currentIdentity & ": PackageDescend Attributes"
418         If (child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1) Then
419             matches = matches + 1
420             Set found = child
        End If
    Next child
423     If matches <> 1 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Path"
425     If PackageHeldCount(found.Path) = 0 Then Exit Function
426     shownOwn = ownName
    stepLabel = currentIdentity & ": PackageDescend Name"
428     shownInner = found.Name
429     If hide Then
430         shownOwn = "(personal, name not logged)"
431         shownInner = "(personal, name not logged)"
    End If
    stepLabel = currentIdentity & ": PackageDescend Name"
434     If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
435         note = "run folder: " & shownOwn & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
437         note = "run folder: " & shownOwn & " holds no part files but one folder, " & shownInner & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    stepLabel = currentIdentity & ": PackageDescend Path"
440     PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String, names As Variant
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
447     Set fs = CreateObject("Scripting.FileSystemObject")
448     names = PackageModelFiles()
449     For i = 0 To UBound(names)
450         fileName = CStr(names(i))
    stepLabel = currentIdentity & ": PackageHoldsText FileExists"
452         If fs.FileExists(folderPath & "\" & fileName) Then
453             heldCount = heldCount + 1
454             If Len(held) > 0 Then held = held & ", "
455             held = held & fileName
        End If
457         If i < 2 Then wanted = wanted & fileName & ", "
    Next i
459     shown = held
460     If heldCount = 0 Then shown = wanted & "..."
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
462     folderCount = fs.GetFolder(folderPath).SubFolders.Count
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
464     otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
465     folderNoun = " folders"
466     If folderCount = 1 Then folderNoun = " folder"
467     fileNoun = " other files"
468     If otherCount = 1 Then fileNoun = " other file"
469     PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(UBound(names) + 1) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
475     On Error Resume Next
476     path = ResolveTemplate("drawing")
477     Err.Clear
478     On Error GoTo 0
479     If Len(path) > 0 Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
485     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
487     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
489     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
491         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
492             If best Is Nothing Then
493                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
495                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
500     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String, fs As Object
505     Set fs = CreateObject("Scripting.FileSystemObject")
506     noun = "drawings"
507     If total = 1 Then noun = "drawing"
508     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
510     If privateCount > 0 Then
    stepLabel = currentIdentity & ": FinishMessage GetBaseName"
512         counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing", " drawings") & " (" & privateIds & ") " & IIf(privateCount = 1, "is", "are") & " in the folder " & fs.GetBaseName(zipPath) & "-private, in the shared Public Documents folder, which other users of this computer can read; " & _
            IIf(privateCount = 1, "it is", "they are") & " not in the zip and not published. " & IIf(privateCount = 1, "It carries", "They carry") & " a personal name or path (the run folder is personal, as you agreed)."
    End If
515     If Not privateRun Then counts = Replace(counts, "(the run folder is personal, as you agreed)", "(see the privacy option lines)")
516     counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
517     If Len(privateStuck) > 0 Then
518         FinishMessage = counts & vbLf & "The zip was not made because these private files could not be moved out of the output folder or removed: " & privateStuck & "; nothing was sent."
    ElseIf sweepListFailed Then
520         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent."
    ElseIf zipMade And privateCount > 0 And made = privateCount Then
522         FinishMessage = counts & vbLf & "Nothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send:" & vbLf & zipPath
    ElseIf zipMade Then
524         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
526         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
533     channel = FreeFile
534     Open folder & "\FixtureDrawings.log" For Append As #channel
535     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
538     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
547     On Error GoTo Failed
548     Set doc = Nothing
549     Set loadedDocs = Nothing
550     privateKept = False
551     attemptErrorsSaved = False
552     started = Timer
553     identity = PackageId(index)
554     currentIdentity = identity
555     currentFolder = folder
556     Set mitigations = CreateObject("Scripting.Dictionary")
557     Set primaryFailures = CreateObject("Scripting.Dictionary")
558     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
559     apiInputs = "": callInputs = ""
560     stepLabel = identity & ": preflight"
561     status = "failed"
562     files = "[]"
563     Set fs = CreateObject("Scripting.FileSystemObject")
564     Select Case PackageState(index)
        Case 1
566             status = "not_scripted"
567             message = PackageReason(index)
        Case Else
569             If major < 26 Then
570                 status = "not_scripted"
571                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
573                 status = "skipped"
574                 message = "the part file is not in this folder"
            Else
576                 AttemptPackage index, folder
577                 status = "ok"
578                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
579                 If privateRun Then
580                     NameHold identity & ".slddrw", "run folder held user name / profile folder", PersonalNameList(packageFolder)
581                     NameHold identity & ".pdf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
582                     NameHold identity & ".dxf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                End If
            End If
    End Select
586     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
589     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
590     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
591     status = "failed"
592     files = "[]"
593     Resume Finished
Finished:
595     On Error GoTo CleanupFailed
596     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
598         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
600         app.CloseDoc doc.GetTitle()
    End If
602     Set doc = Nothing
603     If Not loadedDocs Is Nothing Then
604         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
606             app.CloseDoc CStr(title)
        Next title
    End If
609     Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
611     If status <> "ok" Then
612         removeFailed = PackageRemoveFiles(folder, identity)
613         If Len(removeFailed) > 0 Then
614             AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
615             If privateRun Or privateKept Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed         ' still in the zipped folder: no zip
616             If Len(message) > 0 Then message = message & "; then "
617             message = message & "removing the files failed: " & removeFailed
618             files = "[]"
        End If
    End If
621     On Error GoTo ReportFailed
622     elapsed = Timer - started
623     If elapsed < 0 Then elapsed = elapsed + 86400#
624     PackageRow identity, status, message, files, version, build, elapsed
625     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
626     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
629     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    ' A row that already has an error keeps it; the close failure is added after it, never in its place.
631     If Len(message) > 0 Then
632         message = message & "; then closing failed: " & failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    Else
634         message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    End If
636     status = "failed"
637     files = "[]"
638     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
641     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub NamePrivateCount(ByVal identity As String)
645     privateCount = privateCount + 1
646     privateIds = privateIds & IIf(Len(privateIds) > 0, ", ", "") & identity
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
651     priorRows = resultRows
652     If Len(priorRows) > 0 Then priorRows = priorRows & ","
653     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""setup"":{""name_opt_in"":" & IIf(namesAllowed, "true", "false") & "},""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "" & "}"
657     resultRows = priorRows & resultRow
658     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageMovePrivate(ByVal folder As String, ByVal identity As String) As String
    ' A private drawing's files leave the zipped output folder for the sibling folder <output folder name>-private (same neutral output root). The row's
    ' files list names them with the note that they are on this computer, not in the zip.
    Dim fs As Object, target As String, extension As Variant, listing As String
665     Set fs = CreateObject("Scripting.FileSystemObject")
666     target = folder & "-private"
    stepLabel = currentIdentity & ": PackageMovePrivate FolderExists"
668     If Not fs.FolderExists(target) Then fs.CreateFolder target
669     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageMovePrivate FileExists"
671         If fs.FileExists(fs.BuildPath(target, identity & CStr(extension))) Then fs.DeleteFile fs.BuildPath(target, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageMovePrivate MoveFile"
673         fs.MoveFile fs.BuildPath(folder, identity & CStr(extension)), fs.BuildPath(target, identity & CStr(extension))
674         If Len(listing) > 0 Then listing = listing & ","
    stepLabel = currentIdentity & ": PackageMovePrivate GetFileName"
676         listing = listing & Quote(identity & CStr(extension) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)")
    Next extension
678     PackageMovePrivate = "[" & listing & "]"
End Function

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
684     Set fs = CreateObject("Scripting.FileSystemObject")
685     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
687         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
689         If fs.FileExists(path) Then
690             On Error Resume Next
691             Err.Clear
    stepLabel = currentIdentity & ": PackageRemoveFiles DeleteFile"
693             fs.DeleteFile path
694             If Err.Number <> 0 Then
695                 If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
696                 PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
697                 Err.Clear
            End If
699             On Error GoTo 0
        End If
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
709     identity = currentIdentity
710     Set loadedDocs = New Collection
711     Set fs = CreateObject("Scripting.FileSystemObject")
712     template = ResolveTemplate("drawing")
713     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
715     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
716     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
717     Require model, "The drawing model could not be opened"
718     Set packageModelDoc = model
    stepLabel = currentIdentity & ": AttemptPackage Add"
720     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
722     Set doc = app.NewDocument(template, 0, 0#, 0#)
723     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
725     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
727     attemptOldErrors = doc.ShowFeatureErrorDialog
728     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
730     doc.ShowFeatureErrorDialog = False
731     BuildPackage index
732     PackageFinish
733     BlankProperties
734     BuildPackageTitle index
735     native = identity & ".slddrw"
736     pdfFile = identity & ".pdf"
737     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
739     SaveFile fs.BuildPath(folder, native)
740     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
742     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
744     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
745     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
747     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
752     stepLabel = currentIdentity & ": " & kind & " file check"
753     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
755     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
757     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
759     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
763     packagePart = packageFolder & "\" & partFile
764     packageComponents = Empty
765     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
766     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
767     Set packageViews = CreateObject("Scripting.Dictionary")
768     Set packageRecords = CreateObject("Scripting.Dictionary")
769     Set packageDrops = CreateObject("Scripting.Dictionary")
770     Set packageSpaces = CreateObject("Scripting.Dictionary")
771     Set packageTitle = CreateObject("Scripting.Dictionary")
772     packageOrder = ""
773     packageDimCount = 0
774     packageRatioN = 1#
775     packageRatioD = 1#
776     packageSheetW = 0.297
777     packageSheetH = 0.21
778     packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
783     packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
791     Set fs = CreateObject("Scripting.FileSystemObject")
792     On Error Resume Next
    stepLabel = currentIdentity & ": PackageBomTemplate GetExecutablePath"
794     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": PackageBomTemplate GetExtensionName"
796     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": PackageBomTemplate BuildPath"
798     candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    stepLabel = currentIdentity & ": PackageBomTemplate FileExists"
800     found = fs.FileExists(candidate)
801     If Err.Number <> 0 Then
802         found = False
803         Err.Clear
    End If
805     On Error GoTo 0
806     If found Then
807         If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
808             AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
809             found = False
        End If
    End If
812     If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
813     PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
822     Set fs = CreateObject("Scripting.FileSystemObject")
823     Set baseView = packageViews("base")
824     x = fractionX * packageSheetW
825     y = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackagePartsList Name"
827     configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
828     template = PackageBomTemplate()
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
830     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackagePartsList GetName2"
832     callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": PackagePartsList SelectByID2" & " " & apiInputs & " " & callInputs
834     If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    stepLabel = currentIdentity & ": PackagePartsList InsertBomTable4"
836     Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
838     doc.ClearSelection2 True
839     Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
840     Set tableAnnotation = bomResult
841     Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
842     PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
848     If Len(text) = 0 Or Len(text) > 9 Then Exit Function
849     For i = 1 To Len(text)
850         If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
852     PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
858     text = Trim$(text)
859     opens = InStr(text, "<")
860     Do While opens > 0
861         closes = InStr(opens, text, ">")
862         If closes = 0 Then Exit Do
863         text = Left$(text, opens - 1) & Mid$(text, closes + 1)
864         opens = InStr(text, "<")
    Loop
866     text = LCase$(Trim$(text))
867     If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
868     PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    stepLabel = currentIdentity & ": PackagePartsListCheck RowCount"
878     rowCount = CLng(tableAnnotation.RowCount)
    stepLabel = currentIdentity & ": PackagePartsListCheck ColumnCount"
880     columnCount = CLng(tableAnnotation.ColumnCount)
881     header = -1
882     nameColumn = -1
883     quantityColumn = -1
884     For r = 0 To rowCount - 1
885         For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
887             cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
888             If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
889                 header = r
890                 quantityColumn = c
            End If
        Next c
    Next r
894     If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
895     For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
897         cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
898         If Len(headerText) > 0 Then headerText = headerText & " | "
899         headerText = headerText & cell
900         If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
902     If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
903     count = rowCount - 1
904     If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
905     ReDim names(count - 1)
906     ReDim quantities(count - 1)
907     ReDim used(count - 1)
908     i = 0
909     For r = 0 To rowCount - 1
910         If r <> header Then
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
912             names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
914             quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
915             If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
916             quantities(i) = CLng(quantityText)
917             If Len(got) > 0 Then got = got & ", "
918             got = got & names(i) & " " & CStr(quantities(i))
919             i = i + 1
        End If
    Next r
922     For k = 0 To UBound(rows)
923         matched = False
924         For i = 0 To count - 1
925             If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
926                 used(i) = True
927                 matched = True
928                 Exit For
            End If
        Next i
931         If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
933     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
940     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
942     values = sheetObject.GetProperties2()
943     If Err.Number <> 0 Then
944         Err.Clear
945         Exit Function
    End If
947     On Error GoTo 0
948     If Not IsArray(values) Then Exit Function
949     first = LBound(values)
950     If UBound(values) - first < 6 Then Exit Function
951     same = False
952     If UBound(values) - first >= 7 Then same = values(first + 7)
953     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
959     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
961     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
962     If found = wanted Then Exit Sub
963     mitigation = "drawing-" & what & "-set"
964     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
966     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
968     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
969     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
970     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
971     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
976     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
978     Set sheetObject = drawingInterface.GetCurrentSheet()
979     Require sheetObject, "The new drawing has no current sheet"
980     Set packageSheetObject = sheetObject
981     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
982     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
983     properties = PackageSheetProperties(sheetObject)
984     If paper >= 0 Then
985         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
986         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
987         If CLng(properties(0)) <> paper Then
988             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
991             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
992             properties = PackageSheetProperties(sheetObject)
993             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
994             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
995             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
998     If Not IsEmpty(properties) Then
999         packageSheetW = CDbl(properties(5))
1000         packageSheetH = CDbl(properties(6))
    End If
1002     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
1004     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
1005     packageRatioN = numerator
1006     packageRatioD = denominator
1007     properties = PackageSheetProperties(sheetObject)
1008     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
1010         RecordMitigation "drawing-sheet-scale-from-views", True, True
1011         packageScalePending = True
1012         text = "unknown"
    Else
1014         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
1015         text = CStr(CBool(properties(4)))
    End If
1017     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
1023     wanted = packageRatioN / packageRatioD
1024     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1026     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
1028         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
1030         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1032         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1034         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
1035         If ownD = 0 Then
1036             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
1038             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
1041     If packageScalePending Then
1042         packageScalePending = False
1043         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
1050     doc.ClearSelection2 True
1051     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
1053     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
1054     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
1056     doc.ClearSelection2 True
1057     PackageCheckScale created, what, ownN, ownD
1058     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
1063     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
1065     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
1067     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
1069     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
1071     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
1072     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
1074     doc.ClearSelection2 True
1075     PackageCheckScale created, what, 0#, 0#
1076     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
1081     On Error Resume Next
1082     PackageViewAxis = ViewDrop(view)
1083     If Err.Number <> 0 Then
1084         PackageViewAxis = -1
1085         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
1090     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
1095     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1097     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
1099     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
1101     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1103     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
1110     matrix = view.ModelToViewTransform.ArrayData
1111     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
1115     If PackageViewAxis(view) <> axisIndex Then Exit Function
1116     If signValue <> 0 Then
1117         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
1119     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
1124     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
1125     found = PackageViewAxis(created)
1126     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
1129     matrix = created.ModelToViewTransform.ArrayData
1130     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
1131     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
1132     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
1133     Set packageViews("base") = created
1134     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
1136     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
1141     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
1142     found = PackageViewAxis(created)
1143     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
1145         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1147         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
1148         PackageDeleteView created
1149         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
1150         found = PackageViewAxis(created)
1151         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
1152         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
1154     Set packageViews(direction) = created
1155     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1157     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
1162     If numerator * packageRatioD <> denominator * packageRatioN Then
1163         ownN = numerator
1164         ownD = denominator
    End If
1166     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
1168     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
1169     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
1170     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
1172     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
1178     On Error Resume Next
1179     Set PackageTryPlan = DimensionPlan(records, first, second)
1180     failureNumber = Err.Number
1181     failure = Err.Description
1182     Err.Clear
1183     On Error GoTo 0
1184     If failureNumber <> 0 Then
1185         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
1186         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
1194     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
1196         If plan(k).Exists("rung") Then
1197             PackageRung = plan(k)("rung")
1198             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
1206     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
1208     Set display = view.GetFirstDisplayDimension5()
1209     Do While Not display Is Nothing
1210         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
1212         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
1215     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
1216     failure = Err.Number
1217     Err.Clear
1218     On Error GoTo 0
1219     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
1225     index = packageDimCount
1226     packageDimCount = packageDimCount + 1
1227     If index = 0 Then
1228         ReDim packageValues(0)
    Else
1230         ReDim Preserve packageValues(index)
    End If
1232     packageValues(index) = valueMm
1233     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
1234     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
1235     labels = Split(packageOrder, ",")
1236     For k = 0 To UBound(labels)
1237         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
1239         If Not packageRecords.Exists(key) Then
1240             Set activeView = packageViews(key)
1241             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1242             packageDrops(key) = drop
1243             packageSpaces(key) = spaceName
        End If
1245         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
1246         If Not plan Is Nothing Then
1247             chosen = key
1248             Exit For
        End If
    Next k
1251     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1252     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
1254     outline = activeView.GetOutline()
1255     rung = PackageRung(plan)
1256     If Len(rung) > 0 Then RecordMitigation rung, True, True
1257     On Error Resume Next
1258     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1259     failureNumber = Err.Number
1260     failure = Err.Description
1261     Err.Clear
1262     On Error GoTo 0
1263     If failureNumber <> 0 Then
1264         found = InStr(1, failure, "measured ", vbTextCompare)
1265         stopAt = 0
1266         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1268         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1269             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1271         Err.Raise failureNumber, , failure
    End If
1273     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1274     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
1278         For k = 1 To plan.Count
1279             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
1282         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1283         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
1286     For k = 0 To plan.Count - 1
1287         If k > 0 Then text = text & " + "
1288         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
1291     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1298     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1299     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1300     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1301     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1302     For a = 0 To 1
1303         For b = 0 To 1
1304             For c = 0 To 1
1305                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1306                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1310     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1316     first = LBound(matrix)
1317     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1318     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1319     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
1331     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
1333     matrix = source.ModelToViewTransform.ArrayData
1334     For i = 0 To 2
1335         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
1338     outline = source.GetOutline()
1339     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1340     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1341     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1342     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1343     If PackageBoxFits(matrix, outline) Then
1344         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1348         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
1350         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1351         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1352         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1353         matrix = fitted
1354         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1356     For side = 0 To 1
1357         For i = 0 To 2
1358             point(i) = middle(i)
        Next i
1360         point(cutAxis) = coordinate * 0.001
1361         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1362         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1364     If vertical Then
1365         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1366         firstX = endPoint(0)(0)
1367         secondX = endPoint(0)(0)
1368         firstY = bottomEdge - SECTION_MARGIN
1369         secondY = topEdge + SECTION_MARGIN
    Else
1371         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1372         firstX = leftEdge - SECTION_MARGIN
1373         secondX = rightEdge + SECTION_MARGIN
1374         firstY = endPoint(0)(1)
1375         secondY = endPoint(0)(1)
    End If
1377     placeX = fractionX * packageSheetW
1378     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
1380     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
1382     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1384     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
1386     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1387     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1389     readText = ""
1390     On Error Resume Next
1391     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
1393     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
1395     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
1397     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1398     If Err.Number <> 0 Then
1399         readText = ""
1400         Err.Clear
    End If
1402     On Error GoTo 0
1403     If Len(readText) = 0 Then
1404         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1406         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1409     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1411         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1413         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
1415         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1417         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1418         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
1421     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1422     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1424     doc.ClearSelection2 True
1425     PackageCheckScale created, "section", 0#, 0#
1426     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
1428     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
1430     Set sectionData = created.GetSection()
1431     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
1433     labelText = CStr(sectionData.GetLabel())
1434     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1435     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
1437     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1443     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1444     If Len(listing) = 0 Then listing = "no dimensions"
1445     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1451     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
1453     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
1455     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
1457     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1458         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1460     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1466     shown = False
1467     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
1469     Set titleBlock = packageSheetObject.TitleBlock
1470     If Err.Number <> 0 Then
1471         Err.Clear
1472         Set titleBlock = Nothing
    End If
1474     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1476         notes = titleBlock.GetNotes()
1477         If Err.Number <> 0 Then
1478             Err.Clear
1479             notes = Empty
        End If
    End If
1482     On Error GoTo 0
1483     If Not titleBlock Is Nothing Then
1484         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1486         For Each key In packageTitle.Keys
1487             found = False
1488             If IsArray(notes) Then
1489                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1491                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1494             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1498     For Each key In packageTitle.Keys
1499         If Len(names) > 0 Then names = names & ", "
1500         names = names & CStr(key)
    Next key
1502     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1504         RecordMitigation "title-block-property-only", True, True
1505         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1506         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1508         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1513     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1517     Select Case index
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
1532     Select Case index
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
1548     PackageExtension = ".sldprt"
1549     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1555     PackageDocType = swDocPART
1556     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1561     Select Case index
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
1576     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1581     Select Case index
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
1596     Select Case index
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
1611     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1612     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1613     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1614     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1615     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1616     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1617     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1618     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1619     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1620     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1621     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1622     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1626     PackageProperty "Title", "F04a drawing"
1627     PackageProperty "DrawnBy", "Fixture Builder"
1628     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1632     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1633     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1634     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1635     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1636     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1637     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1638     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1639     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1640     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1641     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1642     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1646     PackageProperty "Title", "D04a drawing"
1647     PackageProperty "DrawnBy", "Fixture Builder"
1648     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1652     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1653     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1654     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1655     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1656     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1657     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1658     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1659     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1660     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1661     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1662     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1663     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1667     PackageProperty "Title", "D06a drawing"
1668     PackageProperty "DrawnBy", "Fixture Builder"
1669     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1673     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1674     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1675     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1676     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1677     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1678     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1679     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1680     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1681     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1682     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1683     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1684     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1688     PackageProperty "Title", "P03a drawing"
1689     PackageProperty "DrawnBy", "Fixture Builder"
1690     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1694     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1695     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1696     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1697     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1698     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1699     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1700     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1701     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1702     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1703     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1704     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1705     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1709     PackageProperty "Title", "P03b drawing"
1710     PackageProperty "DrawnBy", "Fixture Builder"
1711     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1715     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1716     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1717     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1718     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1719     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1720     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1721     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1722     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1723     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1724     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1725     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1726     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1727     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1731     PackageProperty "Title", "P07a drawing"
1732     PackageProperty "DrawnBy", "Fixture Builder"
1733     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1737     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1738     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1739     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1740     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1741     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1742     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1743     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1744     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1745     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1746     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1747     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1751     PackageProperty "Title", "P08a drawing"
1752     PackageProperty "DrawnBy", "Fixture Builder"
1753     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1757     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1758     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1759     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1760     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1761     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1762     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1763     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1764     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1765     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1766     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1767     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1768     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1772     PackageProperty "Title", "P06a drawing"
1773     PackageProperty "DrawnBy", "Fixture Builder"
1774     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1778     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1779     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1780     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1781     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1782     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1783     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1784     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1785     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1786     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1787     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1788     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1789     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1793     PackageProperty "Title", "P06b drawing"
1794     PackageProperty "DrawnBy", "Fixture Builder"
1795     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
1799     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
1800     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
1801     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1802     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1803     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1804     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1805     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1806     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
1807     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
1808     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1809     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
1810     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
1811     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
1815     PackageProperty "Title", "F10a drawing"
1816     PackageProperty "DrawnBy", "Fixture Builder"
1817     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
1821     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
1827     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
1829     parent = fs.GetParentFolderName(path)
1830     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
1832     fs.CreateFolder path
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
1846     On Error Resume Next
1847     If variable = "MYDOCUMENTS" Then
1848         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
1850         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
1851         If value = "%" & variable & "%" Then value = ""
    End If
1853     If Err.Number <> 0 Then value = ""
1854     Err.Clear
1855     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
1860     pub = Replace(EnvText("PUBLIC"), "/", "\")
1861     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
1862         pub = Left$(pub, Len(pub) - 1)
    Loop
1864     If Len(pub) = 0 Then
1865         result = "C:\FixtureBuilder"
    Else
1867         result = pub & "\Documents\FixtureBuilder"
    End If
1869     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
1873     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
1881     inside = (Len(user) >= 3)
1882     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
1883     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
1887     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
1893     If Len(needle) > 0 Then
1894         pos = InStr(1, text, needle, vbBinaryCompare)
1895         Do While pos > 0 And Not found
1896             before = ""
1897             after = ""
1898             If pos > 1 Then before = Mid$(text, pos - 1, 1)
1899             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
1900             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
1901             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
1904     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
1909     If Len(needle) > 0 Then hit = (part = needle)
1910     If Len(needle) > 0 And Not hit Then
1911         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
1913     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
1918     p = LCase$(Replace(Trim$(path), "/", "\"))
1919     Do While Len(p) > 0 And Right$(p, 1) = "\"
1920         p = Left$(p, Len(p) - 1)
    Loop
1922     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
1926     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
1931     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
1932     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
1936     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
1943     t = Trim$(path)
1944     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
1954     p = NormalPath(path)
1955     profile = NormalPath(EnvText("USERPROFILE"))
1956     names(0) = LCase$(EnvText("USERNAME"))
1957     names(1) = LeafOf(profile)
1958     machines(0) = LCase$(EnvText("COMPUTERNAME"))
1959     machines(1) = LCase$(EnvText("USERDOMAIN"))
1960     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
1961     roots(0) = NormalPath(EnvText("OneDrive"))
1962     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
1963     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
1964     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
1965     parts = Split(p, "\")
1966     If identity Then
1967         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
1969     If Len(why) = 0 And identity Then
1970         For k = 0 To 3
1971             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
1974     If Len(why) = 0 And identity Then
1975         For k = 0 To 1
1976             If Len(names(k)) > 0 Then
1977                 For i = 0 To UBound(parts)
1978                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
1983     If Len(why) = 0 And identity Then
1984         For k = 0 To 2
1985             For i = 0 To UBound(parts)
1986                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
1990     If Len(why) = 0 And identity Then
1991         For i = 0 To UBound(parts)
1992             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
1995     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
1996     If Len(why) = 0 Then
1997         For i = 0 To UBound(parts) - 1
1998             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
2003     If Len(why) = 0 Then
2004         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
2006     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
2011     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
2012     If Len(why) = 0 Then
2013         PersonalPathReason = ""
    Else
2015         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
2021     why = PersonalWhy(path, True)
2022     If Len(why) = 0 Then
2023         PersonalTemplateReason = ""
    Else
2025         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
2033     For i = 1 To Len(text)
2034         ch = Mid$(text, i, 1)
2035         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
2036         result = result & ch
    Next i
2038     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
2043     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
2049     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
2055     result = text
2056     If Len(needle) > 0 Then
2057         If NameInsideComponents(LCase$(needle)) Then
2058             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
2059             result = regex.Replace(result, "$1" & marker)
        Else
2061             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
2062             result = regex.Replace(result, "$1" & marker)
        End If
    End If
2065     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
2076     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
2077     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
2078     result = text
2079     Set regex = CreateObject("VBScript.RegExp")
2080     regex.Global = True
2081     regex.IgnoreCase = True
2082     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2083     result = regex.Replace(result, "$1<user>$2<path>")
2084     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
2085     result = regex.Replace(result, "$1<user>")
2086     roots(0) = EnvText("USERPROFILE")
2087     roots(1) = EnvText("OneDrive")
2088     roots(2) = EnvText("OneDriveCommercial")
2089     roots(3) = EnvText("MYDOCUMENTS")
2090     roots(4) = EnvText("OneDriveConsumer")
2091     For k = 0 To 4
2092         If Len(roots(k)) > 0 Then
2093             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2094             result = regex.Replace(result, "<user>$1<path>")
2095             regex.Pattern = RootPattern(roots(k))
2096             result = regex.Replace(result, "<user>")
        End If
    Next k
2099     names(0) = EnvText("USERNAME")
2100     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2102     If Len(names(1)) > Len(names(0)) Then
2103         swap = names(0)
2104         names(0) = names(1)
2105         names(1) = swap
    End If
2107     machines(0) = EnvText("COMPUTERNAME")
2108     machines(1) = EnvText("USERDOMAIN")
2109     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2110     For k = 0 To 1
2111         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2113     For k = 0 To 2
2114         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2116     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2117     result = regex.Replace(result, "$1<share>")
2118     PrivacyScrub = result
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2123     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2129     On Error Resume Next
2130     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
2132     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
2134     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2135     If Err.Number <> 0 Then ZipReady = False
2136     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2142     On Error Resume Next
2143     Set fs = CreateObject("Scripting.FileSystemObject")
2144     If fs.FileExists(errorFile) Then
2145         Set stream = fs.OpenTextFile(errorFile, 1)
2146         text = stream.ReadAll
2147         stream.Close
    End If
2149     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2150     If Len(text) > 300 Then text = Left$(text, 300)
2151     If Len(text) = 0 Then text = "no error text"
2152     ZipErrorHead = PrivacyScrub(text)
2153     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2159     On Error Resume Next
2160     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2162     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2164     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2165     Err.Clear
End Sub

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
2172     ZipRemoveOld folder
2173     quotedFolder = Replace(folder, "'", "''")
2174     quotedZip = Replace(folder & ".zip", "'", "''")
2175     quotedError = Replace(errorFile, "'", "''")
2176     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
2180     code = CreateObject("WScript.Shell").Run(command, 0, True)
2181     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
2183     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2191     On Error GoTo Failed
2192     zipPath = folder & ".zip"
2193     Set fs = CreateObject("Scripting.FileSystemObject")
2194     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
2196     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
2198     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
2200     stream.Close
2201     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2203     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2205     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2207     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
2209     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2210     started = Now
2211     lastSize = -1
2212     Do While DateDiff("s", started, Now) < 120
2213         pause = Timer + 0.25
2214         Do While Timer >= pause - 0.25 And Timer < pause
2215             DoEvents
        Loop
2217         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
2219         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
2221         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
2223             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2224             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
2226                 If innerSpace.Items.Count >= wanted And size > 22 Then
2227                     If size = lastSize Then steady = steady + 1 Else steady = 0
2228                     If steady >= 8 Then
2229                         complete = True
2230                         Exit Do
                    End If
                End If
            End If
        End If
2235         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2238     ZipWithShell = complete And ZipReady(zipPath)
2239     Exit Function
Failed:
2241     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2247     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
2249         If mitigations.Exists(CStr(itemName)) Then
2250             If Len(text) > 0 Then text = text & " "
2251             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2254     ZipMitigationLine = "mitigations: " & text
End Function

Private Function PrivateRunExtra(ByVal folder As String) As String
    ' "" when the folder holds exactly the files a personal run may zip (results.json, FixtureDrawings.log) and no subfolder; else the other names
    ' (names only), or "a folder that could not be listed".
    Dim fs As Object, item As Object, names As String, leaf As String
2261     On Error GoTo unreadable
2262     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2264     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2266         leaf = LCase$(CStr(item.Name))
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2268         If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name)
    Next item
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2271     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2273         names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name) & " (a folder)"
    Next item
2275     PrivateRunExtra = names
2276     Exit Function
unreadable:
2278     PrivateRunExtra = "a folder that could not be listed"
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String, extra As String
2287     zipPath = folder & ".zip"
2288     errorFile = folder & "-zip-error.txt"
2289     On Error Resume Next
2290     ZipRemoveOld folder
    ' A personal run (the drawings package, after OK): every drawing is private and was moved out, so the folder must hold exactly results.json and
    ' FixtureDrawings.log. Checked before every zip route (both Compress-Archive tries and the Shell.Application fallback zip the whole folder):
    ' anything else there, or a folder that cannot be listed, means no zip.
2294     If Len(privateStuck) > 0 Then Exit Function
2295     If privateRun And Not namesAllowed Then
2296         extra = PrivateRunExtra(folder)
2297         If Len(extra) > 0 Then
2298             AppendLog folder, "setup", "zip", 0, 0, "zip: not made: on a personal run the folder may hold only results.json and FixtureDrawings.log; it also holds " & extra
2299             privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & extra
2300             MakeZip = False
2301             Exit Function
        End If
    End If
2304     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
2305     Err.Clear
2306     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
2307     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
2309     app.CloseAllDocuments True
2310     Err.Clear
2311     If ZipPowerShell(folder, errorFile) Then
2312         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
2313         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
2314         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
2315         MakeZip = True: Exit Function
    End If
2317     Err.Clear
2318     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
2319     RecordMitigation "zip-shell-application", True, True
2320     If ZipWithShell(folder) Then
2321         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
2322         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
2323         MakeZip = True
    Else
2325         Err.Clear
2326         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
2328     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
2333     needle = """status"":" & Quote(status) & ",""error"""
2334     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
2340     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
2341     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
2346     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
2348     TryTopologySelect = topology.Select4(appendSelection, data)
2349     Exit Function
Failed:
2351     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
2356     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
2357     mitigations(itemName) = mitigations(itemName) + 1
2358     If primaryFailed Then
2359         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
2360         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
2361         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
2367     For Each itemName In mitigations.Keys
2368         If Len(entries) > 0 Then entries = entries & " "
2369         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
2370         If primaryFailures.Exists(itemName) Then
2371             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2374     If Len(entries) = 0 Then entries = "none"
2375     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
2380     For Each itemName In mitigations.Keys
2381         If Len(entries) > 0 Then entries = entries & ","
2382         counts = "{""count"":" & CStr(mitigations(itemName))
2383         If primaryFailures.Exists(itemName) Then
2384             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
2386         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
2388     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
2393     Set fs = CreateObject("Scripting.FileSystemObject")
2394     If Len(tried) > 0 Then tried = tried & "; "
2395     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
2397     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
2404     Set fs = CreateObject("Scripting.FileSystemObject")
2405     Select Case kind
        Case "part"
2407             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
2409             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
2411             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
2413     If Len(override) > 0 Then
2414         candidate = TryTemplate(override, tried)
2415         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2418     defaultTemplate = app.GetUserPreferenceStringValue(preference)
2419     If Len(defaultTemplate) > 0 Then
2420         candidate = TryTemplate(defaultTemplate, tried)
2421         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2424     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
2426     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2428     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2430     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2432     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2434     extension = fs.GetExtensionName(filename)
2435     For Each folder In Split(folders, ";")
2436         folder = Trim$(CStr(folder))
2437         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2439             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
2440             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2442             match = fs.BuildPath(folder, "*." & extension)
2443             If Len(tried) > 0 Then tried = tried & "; "
2444             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
2446             If fs.FolderExists(folder) Then
2447                 match = Dir$(match)
2448                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2450                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
2451                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
2452                     match = Dir$()
                Loop
            End If
        End If
    Next folder
2457     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
2461     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
2467     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
2468     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
2469     ExportGuard path
2470     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
2475     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
2477     ext = LCase$(fs.GetExtensionName(path))
2478     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
2480     If Not fs.FileExists(path) Then Exit Sub
2481     On Error Resume Next
2482     If ext = "dxf" Then
2483         text = SweepRead(path)
2484         If Err.Number = 0 Then
2485             cleaned = PrivacyScrub(text)
2486             If cleaned <> text Then SweepWrite path, cleaned
        End If
    Else
2489         problem = PdfGuard(path)
    End If
2491     If Err.Number <> 0 Then
2492         problem = "could not be checked"
2493         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
2495     Err.Clear
2496     On Error GoTo 0
2497     If Len(problem) > 0 Then
2498         If ext = "pdf" Then
2499             privateKept = True
2500             pdfPrivateReason = problem
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
2502             NameHold fs.GetFileName(path), problem
2503             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & problem & "; held for the final privacy decision"
2504             Exit Sub
        End If
2506         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
2507         stepLabel = currentIdentity & ": pdf privacy check"
2508         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Sub NameHold(ByVal leaf As String, ByVal reason As String, Optional ByVal rawNames As String = "")
2513     If nameHolds Is Nothing Then Set nameHolds = CreateObject("Scripting.Dictionary")
2514     If nameHolds.Exists(leaf) Then
2515         If InStr(CStr(nameHolds(leaf)), reason) = 0 Then nameHolds(leaf) = CStr(nameHolds(leaf)) & "; " & reason
    Else
2517         nameHolds(leaf) = reason
    End If
2519     If nameFound Is Nothing Then Set nameFound = CreateObject("Scripting.Dictionary")
2520     If Len(rawNames) = 0 Then rawNames = NameValues(reason)
2521     If nameFound.Exists(leaf) Then
2522         If Len(rawNames) > 0 And InStr(CStr(nameFound(leaf)), rawNames) = 0 Then nameFound(leaf) = CStr(nameFound(leaf)) & IIf(Len(CStr(nameFound(leaf))) > 0, ", ", "") & rawNames
    Else
2524         nameFound(leaf) = rawNames
    End If
End Sub

Private Function PersonalNameList(ByVal path As String) As String
    Dim regex As Object, item As Object, words As Variant, word As Variant, result As String, data As String
2530     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PersonalNameList Global"
2532     regex.Global = True
    stepLabel = currentIdentity & ": PersonalNameList IgnoreCase"
2534     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PersonalNameList Pattern"
2536     regex.Pattern = "(^|[\\/])Users[\\/]([^\\/]+)"
    stepLabel = currentIdentity & ": PersonalNameList Execute"
2538     For Each item In regex.Execute(path)
    stepLabel = currentIdentity & ": PersonalNameList SubMatches"
2540         word = CStr(item.SubMatches(1))
2541         If InStr("|public|default|all users|shared|", "|" & LCase$(CStr(word)) & "|") = 0 Then result = CStr(word)
    Next item
2543     data = AsciiLower(BytesAsLatin1(path, "utf-8"))
2544     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2545     For Each word In words
2546         If Len(CStr(word)) > 0 Then
2547             If NeedleInBytes(data, AsciiLower(BytesAsLatin1(CStr(word), "utf-8")), False, NameInsideComponents(LCase$(CStr(word)))) Then
2548                 If InStr(1, result, CStr(word), vbTextCompare) = 0 Then result = result & IIf(Len(result) > 0, ", ", "") & CStr(word)
            End If
        End If
    Next word
2552     PersonalNameList = result
End Function

Private Function NameValues(ByVal reason As String) As String
    Dim words As Variant, kinds As Variant, k As Long, result As String, seen As Object
2557     Set seen = CreateObject("Scripting.Dictionary")
2558     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2559     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2560     For k = 0 To 4
2561         If Len(CStr(words(k))) > 0 And InStr(reason, CStr(kinds(k))) > 0 Then
2562             If Not seen.Exists(CStr(words(k))) Then
2563                 seen.Add CStr(words(k)), True
2564                 If Len(result) > 0 Then result = result & ", "
2565                 result = result & CStr(words(k))
            End If
        End If
    Next k
2569     NameValues = result
End Function

Private Function PlainPlace(ByVal reason As String) As String
    Dim note As Variant, parts As Variant, where As String, kinds As String, place As String
    Dim labels As String, joined As String, values As Variant, k As Long, result As String, seen As Object
2575     Set seen = CreateObject("Scripting.Dictionary")
2576     For Each note In Split(reason, "; ")
2577         parts = Split(CStr(note), " held ", 2)
2578         where = parts(0): kinds = ""
2579         If UBound(parts) > 0 Then kinds = " / " & parts(1) & " / "
2580         Select Case where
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
2591         labels = ""
2592         If InStr(kinds, " / user name / ") > 0 Then labels = labels & "|your name"
2593         If InStr(kinds, " / profile folder / ") > 0 Then labels = labels & "|your profile folder name"
2594         If InStr(kinds, " / computer name / ") > 0 Then labels = labels & "|computer name"
2595         If InStr(kinds, " / domain / ") > 0 Then labels = labels & "|domain name"
2596         If InStr(kinds, " / logon server / ") > 0 Then labels = labels & "|logon server name"
2597         joined = ""
2598         If Len(labels) > 0 Then
2599             values = Split(Mid$(labels, 2), "|")
2600             For k = 0 To UBound(values)
2601                 If k > 0 Then
2602                     If k = UBound(values) Then
2603                         joined = joined & " and "
                    Else
2605                         joined = joined & ", "
                    End If
                End If
2608                 joined = joined & values(k)
            Next k
        End If
2611         If Len(joined) > 0 And joined <> "your name" Then place = place & ": " & joined
    stepLabel = currentIdentity & ": PlainPlace Exists"
2613         If Not seen.Exists(place) Then
    stepLabel = currentIdentity & ": PlainPlace Add"
2615             seen.Add place, True
2616             If Len(result) > 0 Then result = result & "; "
2617             result = result & place
        End If
    Next note
2620     PlainPlace = result
End Function

Private Sub NameFinish(ByVal folder As String)
    Dim tail As String, rowPos As Long, mitigationPos As Long, activeCount As Long, rowAllowed As Boolean
    Dim fs As Object, key As Variant, listing As String, count As Long, answer As Long, regex As Object, rows As Object, row As Object, leafRx As Object, leaf As Object, held As Boolean, prefix As String, updated As String, target As String, reason As String
2626     Set fs = CreateObject("Scripting.FileSystemObject")
2627     namesAllowed = False
2628     If nameHolds Is Nothing Then Exit Sub
2629     For Each key In nameHolds.Keys
2630         If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then
2631             activeCount = activeCount + 1
2632             If Len(CStr(nameFound(key))) > 0 Then
2633                 count = count + 1
2634                 If count <= 15 Then listing = listing & CStr(key) & ": " & CStr(nameFound(key)) & " (" & PlainPlace(CStr(nameHolds(key))) & ")" & vbCrLf
            End If
        End If
    Next key
2638     If activeCount = 0 Then Exit Sub
2639     If count > 15 Then listing = listing & "+" & CStr(count - 15) & " more" & vbCrLf
    ' This one window deliberately displays names. No name list goes through a log or result writer.
2641     If count > 0 And Not IsUnattended() Then answer = MsgBox("These files still contain your name as SolidWorks wrote it:" & vbCrLf & listing & vbCrLf & "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload." & vbCrLf & "Cancel: keep them out of the zip, in the -private folder next to it (not deleted).", vbOKCancel + vbDefaultButton2 + vbInformation, "SolidWorks fixtures")
2642     namesAllowed = (answer = vbOK)
2643     listing = ""
2644     For Each key In nameHolds.Keys
2645         If fs.FileExists(fs.BuildPath(folder, CStr(key))) And Len(CStr(nameFound(key))) > 0 Then listing = listing & IIf(Len(listing) > 0, ", ", "") & CStr(key)
    Next key
2647     If count > 0 Then
2648         If namesAllowed Then
2649             AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: allowed for " & CStr(count) & " file(s); " & listing
        Else
2651             AppendLog folder, "setup", "name opt-in", 0, 0, "not allowed, " & CStr(count) & " file(s) kept private; " & listing
        End If
    End If
2654     Set regex = CreateObject("VBScript.RegExp")
2655     regex.Global = True
2656     regex.Pattern = "\{""id"":""([^""]+)"",""status"":""ok"",""error"":""[^""]*"",""files"":\[[^\]]*\]"
2657     Set rows = regex.Execute(resultRows)
2658     Set leafRx = CreateObject("VBScript.RegExp")
2659     leafRx.Global = True
2660     leafRx.Pattern = """([^""]+)"""
2661     For Each row In rows
2662         prefix = row.Value
2663         listing = Mid$(prefix, InStr(prefix, """files"":") + 8)
2664         held = False
2665         rowAllowed = namesAllowed
2666         reason = ""
2667         For Each leaf In leafRx.Execute(listing)
2668             key = CStr(leaf.SubMatches(0))
2669             If nameHolds.Exists(key) Then
2670                 held = True
2671                 If InStr(reason, CStr(nameHolds(key))) = 0 Then reason = reason & IIf(Len(reason) > 0, "; ", "") & CStr(nameHolds(key))
2672                 If Len(CStr(nameFound(key))) = 0 Then rowAllowed = False
            End If
        Next leaf
2675         If held Then
2676             If rowAllowed Then
2677                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept as written: the volunteer allowed their name (pdf " & reason & ")"
2678                 RecordMitigation "name-allowed", False, True
2679                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "mitigations: name-allowed=1"
2680                 rowPos = InStr(resultRows, prefix)
2681                 mitigationPos = InStr(rowPos + Len(prefix), resultRows, """mitigations"":{") + Len("""mitigations"":{")
2682                 If mitigationPos > Len("""mitigations"":{") Then
2683                     tail = Mid$(resultRows, mitigationPos)
2684                     resultRows = Left$(resultRows, mitigationPos - 1) & """name-allowed"":{""count"":1}" & IIf(Left$(tail, 1) = "}", "", ",") & tail
                End If
            Else
2687                 On Error GoTo MoveFailed
2688                 target = folder & "-private"
2689                 If Not fs.FolderExists(target) Then fs.CreateFolder target
2690                 updated = prefix
2691                 For Each leaf In leafRx.Execute(listing)
2692                     key = CStr(leaf.SubMatches(0))
2693                     fs.MoveFile fs.BuildPath(folder, CStr(key)), fs.BuildPath(target, CStr(key))
2694                     updated = Replace(updated, Quote(CStr(key)), Quote(CStr(key) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"))
                Next leaf
2696                 updated = Replace(updated, "{""id"":", "{""private"":true,""id"":")
2697                 resultRows = Replace(resultRows, prefix, updated)
2698                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept private: the pdf " & reason & "; moved to " & fs.GetFileName(target) & "; not in the zip and not published"
2699                 NamePrivateCount CStr(row.SubMatches(0))
            End If
        End If
NameNextRow:
2703         On Error GoTo 0
    Next row
2705     For Each key In nameHolds.Keys
2706         If Not namesAllowed Or Len(CStr(nameFound(key))) = 0 Then
2707             If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & CStr(key)
        End If
    Next key
2710     resultRows = Replace(resultRows, """name_opt_in"":false", """name_opt_in"":" & IIf(namesAllowed, "true", "false"))
2711     WriteUtf8 fs.BuildPath(folder, "results.json"), "[" & resultRows & "]"
2712     Exit Sub
MoveFailed:
2714     updated = Left$(prefix, InStr(prefix, Quote("files") & ":") + Len(Quote("files") & ":") - 1) & "[]"
2715     updated = Replace(updated, Quote("status") & ":" & Quote("ok"), Quote("status") & ":" & Quote("failed"))
2716     updated = Replace(updated, Quote("error") & ":" & Quote(""), Quote("error") & ":" & Quote("private files could not be moved"))
2717     resultRows = Replace(resultRows, prefix, updated)
2718     tail = NameCleanupFailed(fs, folder, listing, leafRx)
2719     If Len(tail) > 0 Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & tail
2720     Err.Clear
2721     Resume NameNextRow
End Sub

Private Function NameCleanupFailed(ByVal fs As Object, ByVal folder As String, ByVal listing As String, ByVal leafRx As Object) As String
    Dim leaf As Object, key As String, failed As String
2726     On Error Resume Next
2727     For Each leaf In leafRx.Execute(listing)
2728         key = CStr(leaf.SubMatches(0))
2729         If Not SweepDelete(fs, fs.BuildPath(folder, key)) Then failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2730         If Err.Number <> 0 Then
2731             failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2732             Err.Clear
        End If
    Next leaf
2735     NameCleanupFailed = failed
End Function

Private Function PdfBigEndianHit(ByVal data As String, ByVal word As String, ByVal wholeWord As Boolean) As Boolean
    ' Swap only the short needle, not millions of file bytes; the zero byte belongs to the preceding BE character.
    Dim little As String, needle As String, i As Long, pos As Long, before As String, after As String
2741     little = BytesAsLatin1(word, "unicode")
2742     For i = 1 To Len(little) - 1 Step 2
2743         needle = needle & Mid$(little, i + 1, 1) & Mid$(little, i, 1)
    Next i
2745     needle = AsciiLower(needle)
2746     If Len(needle) = 0 Then Exit Function
2747     pos = InStr(1, data, needle, vbBinaryCompare)
2748     Do While pos > 0
2749         before = ""
2750         after = ""
2751         If pos > 2 Then
2752             If Mid$(data, pos - 2, 1) = ChrW(0) Then before = Mid$(data, pos - 1, 1)
        End If
2754         If pos + Len(needle) < Len(data) Then
2755             If Mid$(data, pos + Len(needle), 1) = ChrW(0) Then after = Mid$(data, pos + Len(needle) + 1, 1)
        End If
2757         If wholeWord Then
2758             If Not IsAsciiAlnum(before) And Not IsAsciiAlnum(after) Then PdfBigEndianHit = True: Exit Function
        Else
2760             If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then PdfBigEndianHit = True: Exit Function
        End If
2762         pos = InStr(pos + 1, data, needle, vbBinaryCompare)
    Loop
End Function

Private Function PdfKind(ByVal data As String) As String
    Dim words As Variant, kinds As Variant, k As Long, word As String, f As Variant, scan As String
2768     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2769     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2770     scan = AsciiLower(data)
2771     For k = 0 To 4
2772         word = CStr(words(k))
2773         If Len(word) > 0 Then
2774             For Each f In Array(word, LCase$(word), UCase$(word))
2775                 If NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "utf-8")), False, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "unicode")), True, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(AnsiAsLatin1(CStr(f))), False, NameInsideComponents(LCase$(word))) Or PdfBigEndianHit(scan, CStr(f), NameInsideComponents(LCase$(word))) Then
2776                     If InStr(PdfKind, CStr(kinds(k))) = 0 Then PdfKind = PdfKind & IIf(Len(PdfKind) > 0, " / ", "") & CStr(kinds(k))
2777                     Exit For
                End If
            Next f
        End If
    Next k
End Function

Private Function PdfDecoded(ByVal value As String) As String
    Dim i As Long, c As String, result As String, digits As String, code As Long, k As Long
2786     i = 2
2787     Do While i < Len(value)
2788         c = Mid$(value, i, 1)
2789         If Left$(value, 1) = "<" Then
2790             If InStr("0123456789abcdefABCDEF", c) > 0 Then digits = digits & c
        ElseIf c = "\" Then
2792             i = i + 1
2793             c = Mid$(value, i, 1)
2794             If c >= "0" And c <= "7" Then
2795                 code = 0
2796                 k = 0
2797                 Do While i < Len(value) And k < 3
2798                     c = Mid$(value, i, 1)
2799                     If c < "0" Or c > "7" Then Exit Do
2800                     code = code * 8 + CLng(c)
2801                     i = i + 1
2802                     k = k + 1
                Loop
2804                 result = result & ChrW(code And 255)
2805                 i = i - 1
            Else
2807                 If c = vbCr Or c = vbLf Then
2808                     If c = vbCr And Mid$(value, i + 1, 1) = vbLf Then i = i + 1
                Else
2810                     If c = "n" Then c = vbLf
2811                     If c = "r" Then c = vbCr
2812                     If c = "t" Then c = vbTab
2813                     If c = "b" Then c = ChrW(8)
2814                     If c = "f" Then c = ChrW(12)
2815                     result = result & c
                End If
            End If
        Else
2819             result = result & c
        End If
2821         i = i + 1
    Loop
2823     If Left$(value, 1) = "<" Then
2824         If Len(digits) Mod 2 = 1 Then digits = digits & "0"
2825         For i = 1 To Len(digits) Step 2
2826             result = result & ChrW(CLng("&H" & Mid$(digits, i, 2)))
        Next i
    End If
2829     If Left$(result, 2) = ChrW(254) & ChrW(255) Then
2830         digits = ""
2831         For i = 3 To Len(result) - 1 Step 2
2832             digits = digits & Mid$(result, i + 1, 1) & Mid$(result, i, 1)
        Next i
2834         result = digits
    End If
2836     PdfDecoded = result
End Function

Private Function PdfInStream(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, finish As Long
2841     start = InStrRev(Left$(data, pos), "stream" & vbLf)
2842     If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
2843     Do While start > 1
2844         If Not IsAsciiAlnum(Mid$(data, start - 1, 1)) Then Exit Do
2845         finish = start - 1
2846         start = InStrRev(Left$(data, finish), "stream" & vbLf)
2847         If start = 0 Then start = InStrRev(Left$(data, finish), "stream" & vbCr)
    Loop
2849     If start > 0 Then
2850         finish = InStr(start, data, "endstream")
2851         PdfInStream = (finish = 0 Or pos < finish)
    End If
End Function

Private Function PdfPlan(ByVal data As String, ByRef cleaned As String, ByRef unsafe As Boolean) As String
    Dim outside As String
    Dim regex As Object, found As Object, item As Object, value As String, kind As String, where As String, notes As String, pos As Long, replacement As String, field As String, node As Object, nodes As Object, packet As Object, packets As Object
2858     cleaned = data
2859     unsafe = False
2860     Set regex = CreateObject("VBScript.RegExp")
2861     regex.Global = True
2862     regex.Pattern = "(/([A-Za-z0-9]+)\s*)?(\((\\[\s\S]|[^()\\])*\)|<([0-9a-fA-F\s]*)>)"
2863     Set found = regex.Execute(data)
2864     For Each item In found
2865         value = CStr(item.SubMatches(2))
2866         kind = PdfKind(PdfDecoded(value))
2867         If Len(kind) > 0 Then
2868             where = "/" & CStr(item.SubMatches(1))
2869             If InStr("|Author|Title|Creator|Producer|Subject|Keywords|", "|" & CStr(item.SubMatches(1)) & "|") = 0 Or Len(CStr(item.SubMatches(1))) = 0 Then where = "elsewhere": unsafe = True
2870             If InStrRev(Left$(data, item.FirstIndex), "<<") <= InStrRev(Left$(data, item.FirstIndex), ">>") Then where = "elsewhere": unsafe = True
2871             pos = item.FirstIndex + Len(item.Value) - Len(value) + 1
2872             If PdfInStream(data, pos) Then where = "inside a content stream": unsafe = True
2873             If Len(notes) > 0 Then notes = notes & "; "
2874             notes = notes & where & " held " & kind
2875             If where <> "inside a content stream" And where <> "elsewhere" Then
2876                 replacement = "(" & String$(Len(value) - 2, "x") & ")"
2877                 If Left$(value, 1) = "<" Then replacement = "<" & String$(Len(value) - 2, "0") & ">"
2878                 Mid$(cleaned, pos, Len(value)) = replacement
            End If
        End If
    Next item
2882     regex.Pattern = "<(x:xmpmeta|xmpmeta)\b[\s\S]*?</(x:xmpmeta|xmpmeta)>"
2883     Set packets = regex.Execute(data)
2884     For Each packet In packets
2885         regex.Pattern = "<[^>]*>|[^<]+"
2886         Set nodes = regex.Execute(packet.Value)
2887         field = "elsewhere"
2888         For Each node In nodes
2889             value = node.Value
2890             If Left$(value, 1) = "<" Then
2891                 For Each item In Array("dc:creator", "xmp:CreatorTool", "pdf:Producer", "dc:title", "dc:description", "pdf:Keywords")
2892                     If Left$(value, Len(CStr(item)) + 1) = "<" & CStr(item) Then field = CStr(item)
2893                     If Left$(value, Len(CStr(item)) + 2) = "</" & CStr(item) Then field = "elsewhere"
                Next item
            Else
2896                 kind = PdfKind(value)
2897                 If Len(kind) > 0 Then
2898                     pos = packet.FirstIndex + node.FirstIndex + 1
2899                     where = field
2900                     If PdfInStream(data, pos) Then where = "inside a content stream"
2901                     If Len(notes) > 0 Then notes = notes & "; "
2902                     notes = notes & where & " held " & kind
2903                     If where = "elsewhere" Or where = "inside a content stream" Then
2904                         unsafe = True
                    Else
2906                         Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")
                    End If
                End If
            End If
        Next node
    Next packet
2912     outside = cleaned
2913     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
2914     For Each item In regex.Execute(cleaned)
2915         kind = PdfKind(item.Value)
2916         If Len(kind) > 0 Then
2917             If Len(notes) > 0 Then notes = notes & "; "
2918             notes = notes & "inside a content stream held " & kind
2919             unsafe = True
        End If
2921         Mid$(outside, item.FirstIndex + 1, Len(item.Value)) = String$(Len(item.Value), ChrW(0))
    Next item
2923     kind = PdfKind(outside)
2924     If Len(kind) > 0 Then
2925         If Len(notes) > 0 Then notes = notes & "; "
2926         notes = notes & "elsewhere held " & kind
2927         unsafe = True
    End If
2929     PdfPlan = notes
End Function

Private Sub PdfWrite(ByVal path As String, ByVal data As String)
    Dim stream As Object
2934     Set stream = CreateObject("ADODB.Stream")
2935     stream.Type = 2
2936     stream.Charset = "iso-8859-1"
2937     stream.Open
2938     stream.WriteText data
2939     stream.SaveToFile path, 2
2940     stream.Close
End Sub

Private Function PdfGuard(ByVal path As String) As String
    Dim data As String, cleaned As String, again As String, notes As String, remaining As String, unsafe As Boolean
2945     stepLabel = currentIdentity & ": pdf privacy check"
2946     On Error GoTo Failed
2947     data = ReadLatin1(path, 4194304)
2948     notes = PdfPlan(data, cleaned, unsafe)
2949     If Len(notes) = 0 Then Exit Function
2950     If unsafe Then PdfGuard = notes: Exit Function
2951     PdfWrite path, cleaned
2952     data = ReadLatin1(path, 4194304)
2953     If data <> cleaned Then PdfGuard = notes & "; write/read verification failed": Exit Function
2954     remaining = PdfPlan(data, again, unsafe)
2955     If Len(remaining) > 0 Then PdfGuard = notes & "; re-check found a hit": Exit Function
2956     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & notes & "; replaced in place, re-checked clean"
2957     RecordMitigation "pdf-metadata-scrubbed", False, True
2958     Exit Function
Failed:
2960     If Len(notes) = 0 Then notes = "elsewhere held an unknown name kind"
2961     Err.Clear
2962     PdfGuard = notes & "; could not be checked or scrubbed"
End Function

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
2968     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
2970     value = CStr(doc.SummaryInfo(field))
2971     If Err.Number <> 0 Then
2972         Err.Clear
2973         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
2975         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
2977         result = NEUTRAL_VALUE
    Else
2979         result = "set by SolidWorks (redacted)"
    End If
2981     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
2986     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
2992     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
2997     For field = 2 To 5
2998         status = SummaryStatus(field)
2999         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
3005     labels = Array("author", "keywords", "comment", "savedby")
3006     For field = 2 To 5
3007         status = rbStatus(field)
3008         If Len(status) = 0 Then status = "not read"
3009         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
3011     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
3017     If launched Then
3018         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
3020         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
3022         note = "user name notice: shown, answer OK"
    End If
3024     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
3029     Set stream = CreateObject("ADODB.Stream")
3030     stream.Type = 2
3031     stream.Charset = charset
3032     stream.Open
3033     stream.LoadFromFile path
3034     text = stream.ReadText
3035     stream.Close
3036     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
3042     Set stream = CreateObject("ADODB.Stream")
3043     stream.Type = 2
3044     stream.Charset = "utf-8"
3045     stream.Open
3046     stream.WriteText text
3047     stream.Position = 0
3048     stream.Type = 1
3049     stream.Position = 3
3050     again = stream.Read
3051     stream.Close
3052     same = (UBound(again) = UBound(bytes))
3053     If same Then
3054         For i = 0 To UBound(bytes)
3055             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
3058     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
3066     Set stream = CreateObject("ADODB.Stream")
3067     stream.Type = 1
3068     stream.Open
3069     stream.LoadFromFile path
3070     size = stream.Size
3071     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
3072     If size = 0 Then
3073         stream.Close
3074         sweepEncoding = "utf-8"
3075         SweepRead = ""
3076         Exit Function
    End If
3078     bytes = stream.Read
3079     stream.Close
3080     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
3081         sweepEncoding = "utf-16-le-bom"
3082         SweepRead = SweepText(path, "unicode")
3083         Exit Function
    End If
3085     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
3086         sweepEncoding = "utf-16-be-bom"
3087         SweepRead = SweepText(path, "unicodeFFFE")
3088         Exit Function
    End If
3090     If size >= 3 Then
3091         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
3092             sweepEncoding = "utf-8-bom"
3093             SweepRead = SweepText(path, "utf-8")
3094             Exit Function
        End If
    End If
3097     For i = 0 To UBound(bytes)
3098         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
3100     text = SweepText(path, "utf-8")
3101     If SweepReencodes(text, bytes) Then
3102         sweepEncoding = "utf-8"
3103         SweepRead = text
3104         Exit Function
    End If
3106     sweepEncoding = "ansi"
3107     channel = FreeFile
3108     Open path For Binary Access Read As #channel
3109     text = Space$(LOF(channel))
3110     Get #channel, , text
3111     Close #channel
3112     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
3118     Select Case sweepEncoding
        Case "utf-8"
3120             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
3122             Set stream = CreateObject("ADODB.Stream")
3123             stream.Type = 2
3124             If sweepEncoding = "utf-16-le-bom" Then
3125                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
3127                 stream.Charset = "unicodeFFFE"
            Else
3129                 stream.Charset = "utf-8"
            End If
3131             stream.Open
3132             stream.WriteText text
3133             stream.SaveToFile path, 2
3134             stream.Close
        Case Else
3136             Set fs = CreateObject("Scripting.FileSystemObject")
3137             If fs.FileExists(path) Then fs.DeleteFile path, True
3138             channel = FreeFile
3139             Open path For Binary Access Write As #channel
3140             Put #channel, , text
3141             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
3148     Set stream = CreateObject("ADODB.Stream")
3149     stream.Type = 2
3150     stream.Charset = "iso-8859-1"
3151     stream.Open
3152     stream.LoadFromFile path
3153     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
3154     text = stream.ReadText
3155     stream.Close
3156     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
3162     Set stream = CreateObject("ADODB.Stream")
3163     stream.Type = 2
3164     stream.Charset = charset
3165     stream.Open
3166     stream.WriteText text
3167     stream.Position = 0
3168     stream.Type = 1
3169     If charset = "utf-8" Then skip = 3
3170     If charset = "unicode" Then skip = 2
3171     stream.Position = skip
3172     If stream.Size > skip Then
3173         bytes = stream.Read
3174         For i = 0 To UBound(bytes)
3175             result = result & ChrW(bytes(i))
        Next i
    End If
3178     stream.Close
3179     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
3185     ok = True
3186     For i = 1 To Len(text)
3187         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
3189     If ok Then
3190         For i = 1 To Len(text)
3191             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
3194     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
3200     For code = 65 To 90
3201         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
3203     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
3211     unit = 1
3212     If wide Then unit = 2
3213     If Len(needle) > 0 Then
3214         pos = InStr(1, data, needle, vbBinaryCompare)
3215         Do While pos > 0 And Not found
3216             before = ""
3217             after = ""
3218             If pos > unit Then before = Mid$(data, pos - unit, 1)
3219             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
3220             If word Then
3221                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
3223                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
3225             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
3228     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
3236     data = AsciiLower(ReadLatin1(path, 4194304))
3237     words(0) = EnvText("USERNAME")
3238     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
3239     words(2) = EnvText("COMPUTERNAME")
3240     words(3) = EnvText("USERDOMAIN")
3241     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
3242     For k = 0 To 4
3243         word = words(k)
3244         If Len(word) > 0 Then
3245             isWord = NameInsideComponents(LCase$(word))
3246             forms(0) = word
3247             forms(1) = LCase$(word)
3248             forms(2) = UCase$(word)
3249             For f = 0 To 2
3250                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
3251                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
3252                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
3253                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
3255                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
3260     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3265     For attempt = 1 To 3
3266         If Not done Then
3267             On Error Resume Next
3268             Err.Clear
3269             If fs.FileExists(path) Then fs.DeleteFile path, True
3270             done = (Err.Number = 0 And Not fs.FileExists(path))
3271             Err.Clear
3272             On Error GoTo 0
        End If
    Next attempt
3275     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3280     For attempt = 1 To 3
3281         If Not done Then
3282             On Error Resume Next
3283             Err.Clear
3284             fs.CreateTextFile(path, True).Close
3285             done = (Err.Number = 0)
3286             Err.Clear
3287             On Error GoTo 0
        End If
    Next attempt
3290     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
3294     If Len(notes) > 0 Then notes = notes & " | "
3295     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
3304     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
3305     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
3306     why = "stray file, name found"
3307     On Error Resume Next
3308     hit = StrayHasNeedle(path)
3309     If Err.Number <> 0 Then
3310         hit = True
3311         why = "stray file, unreadable"
3312         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
3314     Err.Clear
3315     On Error GoTo 0
3316     If Not hit Then Exit Sub
3317     If SweepDelete(fs, path) Then
3318         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
3320         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
3322         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3323         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
3331     fileName = fs.GetFileName(path)
3332     ext = LCase$(fs.GetExtensionName(path))
3333     If namesAllowed And ext = "pdf" Then
3334         If Not nameHolds Is Nothing Then
3335             If nameHolds.Exists(fileName) Then Exit Sub
        End If
    End If
3338     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
3339         If Not SweepDelete(fs, path) Then
3340             If SweepTruncate(fs, path) Then
3341                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
3343                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
3346         Exit Sub
    End If
3348     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
3349         SweepStray fs, path, fileName, ext, notes
3350         Exit Sub
    End If
3352     For attempt = 1 To 3
3353         If Not done Then
3354             On Error Resume Next
3355             Err.Clear
3356             text = SweepRead(path)
3357             If Err.Number = 0 Then
3358                 cleaned = PrivacyScrub(text)
3359                 If cleaned <> text Then SweepWrite path, cleaned
            End If
3361             done = (Err.Number = 0)
3362             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
3363             Err.Clear
3364             On Error GoTo 0
        End If
    Next attempt
3367     If done Then Exit Sub
3368     reason = "unreadable"
3369     If capped Then reason = "too large to check (over 4 MB)"
3370     sweepEmptiedCount = sweepEmptiedCount + 1
3371     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
3372     sweepEmptied = sweepEmptied & fileName
3373     If SweepTruncate(fs, path) Then
3374         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
3376         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
3378         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3379         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
3385     sweepListFailed = True
3386     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
3387     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
3392     On Error Resume Next
3393     Err.Clear
3394     Set here = fs.GetFolder(dirPath)
3395     If Err.Number = 0 Then Set children = here.Files
3396     If Err.Number = 0 Then
3397         For Each item In children
3398             list = list & item.Path & vbLf
        Next item
    End If
3401     If Err.Number <> 0 Then SweepListFailure dirPath, notes
3402     entries = Split(list, vbLf)
3403     For i = 0 To UBound(entries)
3404         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
3406     list = ""
3407     If Not here Is Nothing Then Set children = here.SubFolders
3408     If Err.Number = 0 And Not here Is Nothing Then
3409         For Each item In children
3410             list = list & item.Path & vbLf
        Next item
    End If
3413     If Err.Number <> 0 Then SweepListFailure dirPath, notes
3414     entries = Split(list, vbLf)
3415     For i = 0 To UBound(entries)
3416         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
3423     Set fs = CreateObject("Scripting.FileSystemObject")
3424     SweepFolder fs, folder, notes
3425     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
3426     If sweepAnsiSkipped Then
3427         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
3428         sweepAnsiSkipped = False
    End If
3430     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3438     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3440     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3442     doc.SummaryInfo(4) = ""
3443     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3445     doc.SummaryInfo(5) = NEUTRAL_VALUE
3446     Err.Clear
3447     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
3449     Set manager = doc.Extension.CustomPropertyManager("")
3450     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
3452         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
3454         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
3457     configs = doc.GetConfigurationNames()
3458     If Not IsEmpty(configs) Then
3459         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
3461             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
3462             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
3464                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
3466                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
3474     text = Replace(text, "\", "\\")
3475     text = Replace(text, Chr$(34), "\" & Chr$(34))
3476     text = Replace(text, vbCr, "\r")
3477     text = Replace(text, vbLf, "\n")
3478     text = Replace(text, vbTab, "\t")
3479     For code = 0 To 31
3480         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
3482     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
3487     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
3488     Set regex = CreateObject("VBScript.RegExp")
3489     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
3493     text = PrivacyScrub(text)
3494     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
3495     text = regex.Replace(text, "<path>")
3496     regex.Pattern = "\\\\[^\s""']+"
3497     text = regex.Replace(text, "<path>")
3498     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
3499     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
3504     Set stream = CreateObject("ADODB.Stream")
3505     stream.Type = 2
3506     stream.Charset = "utf-8"
3507     stream.Open
3508     stream.WriteText text
3509     stream.Position = 0
3510     stream.Type = 1
3511     stream.Position = 3
3512     Set binaryStream = CreateObject("ADODB.Stream")
3513     binaryStream.Type = 1
3514     binaryStream.Open
3515     stream.CopyTo binaryStream
3516     binaryStream.SaveToFile path, 2
3517     binaryStream.Close
3518     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
3524     If Not replayingPicks Then RememberPick entity, appendSelection, mark
3525     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
3527     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
3529     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
3532     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
3534     If TypeOf entity Is SldWorks.SketchSegment Then
3535         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
3537         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
3539         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
3543         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3544         selected = TryTopologySelect(topology, appendSelection, data)
3545         afterSelect = before
3546         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
3548             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
3549             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
3550             If Select4Grew(appendSelection, before, afterSelect) Then
3551                 RecordMitigation "select4-false-but-selected", True
3552                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
3553                 selected = True
            End If
        End If
3556         If Not selected Then
3557             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
3559             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
3560                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
3562             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
3569     If Not appendSelection Then pickCount = 0
3570     If pickCount < 0 Then Exit Sub
3571     If pickCount > 3 Then
3572         pickCount = -1
3573         Exit Sub
    End If
3575     Set pickEntities(pickCount) = entity
3576     pickAppends(pickCount) = appendSelection
3577     pickMarks(pickCount) = mark
3578     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
3584     If appendSelection Then
3585         Select4Grew = (after = before + 1)
    Else
3587         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
3596     If Not appendSelection Then Exit Function
3597     RecordMitigation "multiselect2-append-count", True
3598     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3599     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3600     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3601     If after <> before + 1 Then Exit Function
3602     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
3603     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
3609     If Not IsArray(matrix) Then Exit Function
3610     first = LBound(matrix)
3611     If UBound(matrix) - first < 12 Then Exit Function
3612     For i = 0 To 12
3613         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
3615     For i = 0 To 2
3616         For j = 0 To 2
3617             dot = 0#
3618             For k = 0 To 2
3619                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
3621             expected = 0#
3622             If i = j Then expected = 1#
3623             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
3626     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
3632     first = LBound(matrix)
3633     scaleFactor = CDbl(matrix(first + 12))
3634     For j = 0 To 2
3635         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
3637     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
3642     For i = LBound(values) To UBound(values)
3643         If i > LBound(values) Then text = text & ","
3644         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
3646     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
3650     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
3660     matrix = view.ModelToViewTransform.ArrayData
3661     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
3662     first = LBound(matrix)
3663     For i = 0 To 5
3664         ones = 0
3665         zeros = 0
3666         For j = 0 To 2
3667             If i < 3 Then
3668                 value = CDbl(matrix(first + 3 * i + j))
            Else
3670                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
3672             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
3673             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
3675         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
3677     For i = 0 To 2
3678         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
3685     first = LBound(matrix)
3686     For j = 0 To 2
3687         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
3689     For i = 0 To 2
3690         For j = 0 To 2
3691             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3694     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
3700     first = LBound(matrix)
3701     For i = 0 To 2
3702         For j = 0 To 2
3703             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3706     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
3710     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3718     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3723     For i = 0 To 2
3724         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3726     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3732     stored = record(key)
3733     If convert = 0 Then
3734         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3736         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
3743     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
3745         Set curve = entity.GetCurve()
3746         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
3748             If curve.IsLine() Then
3749                 Set record = CreateObject("Scripting.Dictionary")
3750                 record("kind") = "line"
3751                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
3753                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
3755                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
3757                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
3760                 parameters = curve.CircleParams
3761                 Set record = CreateObject("Scripting.Dictionary")
3762                 record("kind") = "circle"
3763                 Set record("entity") = entity
3764                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
3766                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
3767                 record("radius") = CDbl(parameters(6))
3768                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
3770                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function ShiftPoint(ByVal point As Variant, ByVal shift As Variant) As Variant
3777     ShiftPoint = Array(CDbl(point(0)) + CDbl(shift(0)), CDbl(point(1)) + CDbl(shift(1)), CDbl(point(2)) + CDbl(shift(2)))
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal shift As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once moved by `shift`?
    Dim record As Object
3783     For Each record In mine
3784         If Not InsideBox(ShiftPoint(record("p0"), shift), box(1), box(2)) Then Exit Function
3785         If record("kind") = "line" Then
3786             If Not InsideBox(ShiftPoint(record("p1"), shift), box(1), box(2)) Then Exit Function
        End If
    Next record
3789     ComponentFits = True
End Function

Private Function AssemblyOwnPrefix(ByVal prefix As String, ByVal own As String) As Boolean
    Dim tail As String, i As Long
3794     If Len(own) = 0 Then Exit Function
3795     If StrComp(prefix, own, vbTextCompare) = 0 Then AssemblyOwnPrefix = True: Exit Function
3796     If StrComp(Left$(prefix, Len(own) + 1), own & "-", vbTextCompare) <> 0 Then Exit Function
3797     tail = Mid$(prefix, Len(own) + 2)
3798     If Len(tail) = 0 Then Exit Function
3799     For i = 1 To Len(tail)
3800         If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Exit Function
    Next i
3802     AssemblyOwnPrefix = True
End Function

Private Sub AddAssemblyEdges(ByVal view As Object, ByVal components As Variant, ByVal found As Collection, ByVal assemblyName As String)
    ' The drawing view of an assembly (D19a): IView.GetVisibleEntities2 takes the component whose edges are wanted (Nothing gives a part's), so each component
    ' the view shows is asked in turn (IView.GetVisibleComponents). components(k) = Array(name, low, high, shift) in meters: the component's box in the assembly
    ' and where its own origin stands there. The reported points are taken as assembly coordinates when they all lie in that box, else as the part's own
    ' coordinates moved by the shift (mitigation drawing-assembly-edges-part-space); when neither fits, the recipe fails naming the component.
    Dim shown As Variant, component As Variant, label As String, k As Long, which As Long, raw As Variant, mine As Collection, record As Object
    Dim shift As Variant, seen As String, viewName As String, moved As Boolean, box As Variant, size As Long, shownNames As String, shownCount As Long
    stepLabel = currentIdentity & ": AddAssemblyEdges GetName2"
3813     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
3815     shown = view.GetVisibleComponents()
3816     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
3818     For Each component In shown
3819         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
3821         shownNames = shownNames & CStr(component.Name2)
3822         shownCount = shownCount + 1
    Next component
3824     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
3825     seen = ","
3826     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
3828         label = CStr(component.Name2)
3829         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
        ' Only a prefix that is exactly the assembly's own name is removed: a component under any other prefix (sub-1/pin-1) is not top-level and never matches.
3831         If InStr(label, "/") > 0 Then
3832             If AssemblyOwnPrefix(Left$(label, InStr(label, "/") - 1), assemblyName) And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)
        End If
3834         size = Len(label)
3835         Do While size > 0
3836             If Mid$(label, size, 1) Like "#" Then
3837                 size = size - 1
            Else
3839                 Exit Do
            End If
        Loop
3842         If size > 0 And size < Len(label) Then
3843             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
3845         which = -1
3846         For k = 0 To UBound(components)
3847             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
3849         If which >= 0 Then
3850             box = components(which)
3851             label = CStr(components(which)(0))
3852             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
3854             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
3855             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
3856             Set mine = New Collection
3857             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
3859             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
3860             shift = Array(0#, 0#, 0#)
3861             moved = False
3862             If Not ComponentFits(mine, box, shift) Then
3863                 shift = box(3)
3864                 moved = True
3865                 If Not ComponentFits(mine, box, shift) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
3867             If moved Then
3868                 RecordMitigation "drawing-assembly-edges-part-space", True, True
3869                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
3871             For Each record In mine
3872                 record("p0") = ShiftPoint(record("p0"), shift)
3873                 If record("kind") = "line" Then record("p1") = ShiftPoint(record("p1"), shift)
3874                 If record("kind") = "circle" Then record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(record("raw")(3)), CDbl(record("raw")(4)), CDbl(record("raw")(5)), CDbl(record("raw")(6)))
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
3876                 found.Add record
            Next record
        End If
    Next component
3880     For k = 0 To UBound(components)
3881         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String, Optional ByVal components As Variant, Optional ByVal assemblyName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails. An assembly's view is read component by component (AddAssemblyEdges).
    Dim matrix As Variant, raw As Variant, found As Collection, record As Object
    Dim convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
3892     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
3894     matrix = view.ModelToViewTransform.ArrayData
3895     drop = ViewDrop(view)
3896     Set found = New Collection
3897     If IsArray(components) Then
3898         AddAssemblyEdges view, components, found, assemblyName
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
3901         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
3902         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
3903         AddEdgeRecords found, raw
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
3906     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3907     chosen = -1
3908     For convert = 0 To 1
3909         ok = True
3910         For Each record In found
3911             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3912             If record("kind") = "line" Then
3913                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3916         If ok Then
3917             chosen = convert
3918             Exit For
        End If
    Next convert
3921     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3922     spaceName = IIf(chosen = 0, "model", "view")
3923     For Each record In found
3924         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3925         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
3926         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
3929             axis = record("axis")
3930             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
3932             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
3933             If Abs(size - 1#) > 0.000001 Then
3934                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
3936                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
3938                 record("faceOn") = 0
            Else
3940                 record("faceOn") = -1
            End If
3942             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
3945     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3951     For Each record In records
3952         If record("kind") = "line" Then
3953             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3954                 Set PlanSingle = record
3955                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
3964     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
3966     For Each key In record.Keys
3967         If IsObject(record(key)) Then
3968             Set copy(key) = record(key)
        Else
3970             copy(key) = record(key)
        End If
    Next key
3973     copy("rung") = rung
3974     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
3980     For Each record In records
3981         If record("kind") = "circle" Then
3982             If record("faceOn") = 1 Then
3983                 centre = record("a")
3984                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
3986                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
3987                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3997     For Each record In records
3998         If record("kind") = "line" Then
3999             a = record("a")
4000             b = record("b")
4001             runX = b(0) - a(0)
4002             runY = b(1) - a(1)
4003             size = Sqr(runX * runX + runY * runY)
4004             If size > 0.000000001 Then
4005                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
4006                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
4007                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
4008                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
4009                         Set PlanLine = record
4010                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
4021     For Each record In records
4022         If record("kind") = "circle" Then
4023             If NearFlat(record("a"), point) Then
4024                 Set PlanReference = record
4025                 Exit Function
            End If
        End If
    Next record
4029     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
4036     For Each record In records
4037         If record("kind") = "circle" Then
4038             If record("faceOn") = 0 Then
4039                 centre = record("a")
4040                 axisFlat = record("flatAxis")
4041                 runX = point(0) - centre(0)
4042                 runY = point(1) - centre(1)
4043                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
4045                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
4046                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
4057     dx = second(0) - first(0)
4058     dy = second(1) - first(1)
4059     length = Sqr(dx * dx + dy * dy)
4060     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
4061     Set lineRecord = PlanSingle(records, first, second)
4062     If Not lineRecord Is Nothing Then
4063         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4065         DimensionPlan.Add lineRecord
4066         Exit Function
    End If
4068     Set one = PlanReference(records, first, dx / length, dy / length)
4069     Set two = PlanReference(records, second, dx / length, dy / length)
4070     If Not one Is Nothing And Not two Is Nothing Then
4071         If Not one Is two Then
4072             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4074             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4076             DimensionPlan.Add two
4077             Exit Function
        End If
    End If
4080     Set lineRecord = PlanDiameter(records, first, second, length)
4081     If Not lineRecord Is Nothing Then
4082         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4084         DimensionPlan.Add lineRecord
4085         Exit Function
    End If
4087     Set one = PlanRim(records, first, dx / length, dy / length)
4088     Set two = PlanRim(records, second, dx / length, dy / length)
4089     If one Is Nothing And two Is Nothing Then Exit Function
4090     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
4091     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
4092     If one Is Nothing Or two Is Nothing Then Exit Function
4093     If one("entity") Is two("entity") Then Exit Function
4094     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4096     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4098     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
4102     On Error GoTo Failed
4103     Pick entity, appendSelection, 0
4104     TryPick = True
4105     Exit Function
Failed:
4107     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
4113     For Each record In plan
4114         If Len(kinds) > 0 Then kinds = kinds & "+"
4115         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
4118     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
4120     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4122     doc.ClearSelection2 True
4123     Set pickView = view
4124     i = 0
4125     For Each record In plan
4126         If Not TryPick(record("entity"), i > 0) Then
4127             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
4129             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
4130             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
4132         i = i + 1
    Next record
4134     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
4136     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
4138     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
4140     Set display = doc.AddDimension2(textX, textY, 0#)
4141     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
4143     Set dimensionValue = display.GetDimension2(0)
4144     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
4146     measured = dimensionValue.SystemValue / 0.001
4147     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4149     doc.ClearSelection2 True
4150     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
4156     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
4158     Set view = drawingInterface.GetFirstView()
4159     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
4161         Set display = view.GetFirstDisplayDimension5()
4162         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
4164             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
4165             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
4167             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
4169             If seen.Exists(key) Then
4170                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
4173                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
4176             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
4179         Set view = view.GetNextView()
    Loop
4181     For i = LBound(expected) To UBound(expected)
4182         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
4184         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
4185         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
4187             seen.Remove key
        Else
4189             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
4193     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
4194     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
4201     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
4203     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
4204     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
4206     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
4207     If Err.Number = 0 Then SaveFile path
4208     failureNumber = Err.Number
4209     failure = Err.Description
4210     failingStep = stepLabel
4211     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
4213     app.SetUserPreferenceIntegerValue swDxfVersion, previous
4214     stepLabel = failingStep
4215     On Error GoTo 0
4216     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
4217     stepLabel = currentIdentity & ": DXF file check"
4218     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
4220     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
4222     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
4224     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
