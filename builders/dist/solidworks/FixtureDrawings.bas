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
285     If Len(scanTempDir) > 0 Then ScanTempRemove scanTempDir
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
287     If Len(folder) > 0 And Not swept Then
288         swept = True
289         sweepNotes = PrivacySweep(folder)
290         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
292     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
294     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
295     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
296     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
298     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
299     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
300     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
302     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
303     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
304     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
306     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
307     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
308     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
310     If Len(finalMessage) > 0 Then
311         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
313         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
315             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
318             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
320         Err.Clear
321         MsgBox PrivacyScrub(finishText), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
329     rootFolder = OUTPUT_FOLDER
330     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
331     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
332     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
338     If Not DriveRooted(runFolder) Then
339         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
347     note = ""
348     why = PersonalWhy(runFolder, True)
349     If Len(why) = 0 Then Exit Function
350     If IsUnattended() Then
351         note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
353         note = "run folder: personal (" & why & "); drawing anyway on OK"
354         Exit Function
    Else
356         note = "run folder: personal (" & why & "); cancelled"
    End If
358     PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
363     PackageCheckScope = "output folder and run folder"
364     If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageModelName() As String
    ' The assembly's own name (its file name without the extension): the one prefix a component name may carry and still be top-level.
    Dim fs As Object
370     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageModelName GetBaseName"
372     PackageModelName = fs.GetBaseName(packagePart)
End Function

Private Function PackageModelFiles() As Variant
    ' The model file names the drawings need, one each (a model two drawings share counts once).
    Dim names() As String, total As Long, i As Long, k As Long, fileName As String, seen As Boolean
378     ReDim names(0 To PackageCount() - 1)
379     For i = 0 To PackageCount() - 1
380         fileName = PackageModel(i) & PackageExtension(i)
381         seen = False
382         For k = 0 To total - 1
383             If names(k) = fileName Then seen = True
        Next k
385         If Not seen Then
386             names(total) = fileName
387             total = total + 1
        End If
    Next i
390     ReDim Preserve names(0 To total - 1)
391     PackageModelFiles = names
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, names As Variant, i As Long
397     Set fs = CreateObject("Scripting.FileSystemObject")
398     names = PackageModelFiles()
399     For i = 0 To UBound(names)
    stepLabel = currentIdentity & ": PackageHeldCount FileExists"
401         If fs.FileExists(folderPath & "\" & CStr(names(i))) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String, ByVal hide As Boolean) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String, shownOwn As String, shownInner As String
410     note = ""
411     PackageDescend = runFolder
412     If PackageHeldCount(runFolder) > 0 Then Exit Function
413     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageDescend GetFileName"
415     ownName = fs.GetFileName(runFolder)
    stepLabel = currentIdentity & ": PackageDescend GetFolder"
417     For Each child In fs.GetFolder(runFolder).SubFolders
        ' A junction or symbolic link (a reparse point) is never descended into.
    stepLabel = currentIdentity & ": PackageDescend Attributes"
420         If (child.Attributes And 1024) = 0 And (StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1) Then
421             matches = matches + 1
422             Set found = child
        End If
    Next child
425     If matches <> 1 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Path"
427     If PackageHeldCount(found.Path) = 0 Then Exit Function
428     shownOwn = ownName
    stepLabel = currentIdentity & ": PackageDescend Name"
430     shownInner = found.Name
431     If hide Then
432         shownOwn = "(personal, name not logged)"
433         shownInner = "(personal, name not logged)"
    End If
    stepLabel = currentIdentity & ": PackageDescend Name"
436     If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
437         note = "run folder: " & shownOwn & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
439         note = "run folder: " & shownOwn & " holds no part files but one folder, " & shownInner & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    stepLabel = currentIdentity & ": PackageDescend Path"
442     PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String, names As Variant
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
449     Set fs = CreateObject("Scripting.FileSystemObject")
450     names = PackageModelFiles()
451     For i = 0 To UBound(names)
452         fileName = CStr(names(i))
    stepLabel = currentIdentity & ": PackageHoldsText FileExists"
454         If fs.FileExists(folderPath & "\" & fileName) Then
455             heldCount = heldCount + 1
456             If Len(held) > 0 Then held = held & ", "
457             held = held & fileName
        End If
459         If i < 2 Then wanted = wanted & fileName & ", "
    Next i
461     shown = held
462     If heldCount = 0 Then shown = wanted & "..."
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
464     folderCount = fs.GetFolder(folderPath).SubFolders.Count
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
466     otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
467     folderNoun = " folders"
468     If folderCount = 1 Then folderNoun = " folder"
469     fileNoun = " other files"
470     If otherCount = 1 Then fileNoun = " other file"
471     PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(UBound(names) + 1) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
477     On Error Resume Next
478     path = ResolveTemplate("drawing")
479     Err.Clear
480     On Error GoTo 0
481     If Len(path) > 0 Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
487     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
489     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
491     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
493         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
494             If best Is Nothing Then
495                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
497                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
502     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String, fs As Object
507     Set fs = CreateObject("Scripting.FileSystemObject")
508     noun = "drawings"
509     If total = 1 Then noun = "drawing"
510     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
512     If privateCount > 0 Then
    stepLabel = currentIdentity & ": FinishMessage GetBaseName"
514         counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing", " drawings") & " (" & privateIds & ") " & IIf(privateCount = 1, "is", "are") & " in the folder " & fs.GetBaseName(zipPath) & "-private, in the shared Public Documents folder, which other users of this computer can read; " & _
            IIf(privateCount = 1, "it is", "they are") & " not in the zip and not published. " & IIf(privateCount = 1, "It carries", "They carry") & " a personal name or path (the run folder is personal, as you agreed)."
    End If
517     If Not privateRun Then counts = Replace(counts, "(the run folder is personal, as you agreed)", "(see the privacy option lines)")
518     counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
519     If Len(privateStuck) > 0 Then
520         FinishMessage = counts & vbLf & "The zip was not made because kept in place, not zipped: could not move to the -private folder (see the row error): " & privateStuck & "; nothing was sent."
    ElseIf sweepListFailed Then
522         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent."
    ElseIf zipMade And privateCount > 0 And made = privateCount Then
524         FinishMessage = counts & vbLf & "Nothing else needs posting: the zip holds only results.json and the log, which hold no path, and it is the only file to send:" & vbLf & zipPath
    ElseIf zipMade Then
526         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
528         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
535     channel = FreeFile
536     Open folder & "\FixtureDrawings.log" For Append As #channel
537     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
540     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
549     On Error GoTo Failed
550     Set doc = Nothing
551     Set loadedDocs = Nothing
552     privateKept = False
553     attemptErrorsSaved = False
554     started = Timer
555     identity = PackageId(index)
556     currentIdentity = identity
557     currentFolder = folder
558     Set mitigations = CreateObject("Scripting.Dictionary")
559     Set primaryFailures = CreateObject("Scripting.Dictionary")
560     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
561     apiInputs = "": callInputs = ""
562     stepLabel = identity & ": preflight"
563     status = "failed"
564     files = "[]"
565     Set fs = CreateObject("Scripting.FileSystemObject")
566     Select Case PackageState(index)
        Case 1
568             status = "not_scripted"
569             message = PackageReason(index)
        Case Else
571             If major < 26 Then
572                 status = "not_scripted"
573                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
575                 status = "skipped"
576                 message = "the part file is not in this folder"
            Else
578                 AttemptPackage index, folder
579                 status = "ok"
580                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
581                 If privateRun Then
582                     NameHold identity & ".slddrw", "run folder held user name / profile folder", PersonalNameList(packageFolder)
583                     NameHold identity & ".pdf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
584                     NameHold identity & ".dxf", "run folder held user name / profile folder", PersonalNameList(packageFolder)
                End If
            End If
    End Select
588     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
591     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
592     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
593     status = "failed"
594     files = "[]"
595     Resume Finished
Finished:
597     On Error GoTo CleanupFailed
598     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
600         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
602         app.CloseDoc doc.GetTitle()
    End If
604     Set doc = Nothing
605     If Not loadedDocs Is Nothing Then
606         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
608             app.CloseDoc CStr(title)
        Next title
    End If
611     Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
613     If status <> "ok" Then
614         removeFailed = PackageRemoveFiles(folder, identity)
615         If Len(removeFailed) > 0 Then
616             AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
617             If privateRun Or privateKept Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & removeFailed         ' still in the zipped folder: no zip
618             If Len(message) > 0 Then message = message & "; then "
619             message = message & "removing the files failed: " & removeFailed
620             files = "[]"
        End If
    End If
623     On Error GoTo ReportFailed
624     elapsed = Timer - started
625     If elapsed < 0 Then elapsed = elapsed + 86400#
626     PackageRow identity, status, message, files, version, build, elapsed
627     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
628     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
631     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
    ' A row that already has an error keeps it; the close failure is added after it, never in its place.
633     If Len(message) > 0 Then
634         message = message & "; then closing failed: " & failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    Else
636         message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
    End If
638     status = "failed"
639     files = "[]"
640     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
643     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub NamePrivateCount(ByVal identity As String)
647     privateCount = privateCount + 1
648     privateIds = privateIds & IIf(Len(privateIds) > 0, ", ", "") & identity
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
653     priorRows = resultRows
654     If Len(priorRows) > 0 Then priorRows = priorRows & ","
655     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""setup"":{""name_opt_in"":" & IIf(namesAllowed, "true", "false") & "},""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "" & "}"
659     resultRows = priorRows & resultRow
660     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
666     Set fs = CreateObject("Scripting.FileSystemObject")
667     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
669         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
671         If fs.FileExists(path) Then
    stepLabel = currentIdentity & ": PackageRemoveFiles Exists"
673             If nameHolds.Exists(identity & CStr(extension)) Then
674                 privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & identity & CStr(extension)
675                 GoTo KeepHeldFile
            End If
677             On Error Resume Next
678             Err.Clear
    stepLabel = currentIdentity & ": PackageRemoveFiles DeleteFile"
680             fs.DeleteFile path
681             If Err.Number <> 0 Then
682                 If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
683                 PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
684                 Err.Clear
            End If
686             On Error GoTo 0
        End If
KeepHeldFile:
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
697     identity = currentIdentity
698     Set loadedDocs = New Collection
699     Set fs = CreateObject("Scripting.FileSystemObject")
700     template = ResolveTemplate("drawing")
701     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
703     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
704     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
705     Require model, "The drawing model could not be opened"
706     Set packageModelDoc = model
    stepLabel = currentIdentity & ": AttemptPackage Add"
708     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
710     Set doc = app.NewDocument(template, 0, 0#, 0#)
711     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
713     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
715     attemptOldErrors = doc.ShowFeatureErrorDialog
716     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
718     doc.ShowFeatureErrorDialog = False
719     BuildPackage index
720     PackageFinish
721     BlankProperties
722     BuildPackageTitle index
723     native = identity & ".slddrw"
724     pdfFile = identity & ".pdf"
725     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
727     SaveFile fs.BuildPath(folder, native)
728     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
730     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
732     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
733     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
735     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
740     stepLabel = currentIdentity & ": " & kind & " file check"
741     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
743     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
745     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
747     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
751     packagePart = packageFolder & "\" & partFile
752     packageComponents = Empty
753     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
754     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
755     Set packageViews = CreateObject("Scripting.Dictionary")
756     Set packageRecords = CreateObject("Scripting.Dictionary")
757     Set packageDrops = CreateObject("Scripting.Dictionary")
758     Set packageSpaces = CreateObject("Scripting.Dictionary")
759     Set packageTitle = CreateObject("Scripting.Dictionary")
760     packageOrder = ""
761     packageDimCount = 0
762     packageRatioN = 1#
763     packageRatioD = 1#
764     packageSheetW = 0.297
765     packageSheetH = 0.21
766     packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
771     packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
779     Set fs = CreateObject("Scripting.FileSystemObject")
780     On Error Resume Next
    stepLabel = currentIdentity & ": PackageBomTemplate GetExecutablePath"
782     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": PackageBomTemplate GetExtensionName"
784     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": PackageBomTemplate BuildPath"
786     candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    stepLabel = currentIdentity & ": PackageBomTemplate FileExists"
788     found = fs.FileExists(candidate)
789     If Err.Number <> 0 Then
790         found = False
791         Err.Clear
    End If
793     On Error GoTo 0
794     If found Then
795         If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
796             AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
797             found = False
        End If
    End If
800     If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
801     PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
810     Set fs = CreateObject("Scripting.FileSystemObject")
811     Set baseView = packageViews("base")
812     x = fractionX * packageSheetW
813     y = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackagePartsList Name"
815     configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
816     template = PackageBomTemplate()
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
818     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackagePartsList GetName2"
820     callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": PackagePartsList SelectByID2" & " " & apiInputs & " " & callInputs
822     If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    stepLabel = currentIdentity & ": PackagePartsList InsertBomTable4"
824     Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
826     doc.ClearSelection2 True
827     Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
828     Set tableAnnotation = bomResult
829     Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
830     PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
836     If Len(text) = 0 Or Len(text) > 9 Then Exit Function
837     For i = 1 To Len(text)
838         If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
840     PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
846     text = Trim$(text)
847     opens = InStr(text, "<")
848     Do While opens > 0
849         closes = InStr(opens, text, ">")
850         If closes = 0 Then Exit Do
851         text = Left$(text, opens - 1) & Mid$(text, closes + 1)
852         opens = InStr(text, "<")
    Loop
854     text = LCase$(Trim$(text))
855     If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
856     PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    stepLabel = currentIdentity & ": PackagePartsListCheck RowCount"
866     rowCount = CLng(tableAnnotation.RowCount)
    stepLabel = currentIdentity & ": PackagePartsListCheck ColumnCount"
868     columnCount = CLng(tableAnnotation.ColumnCount)
869     header = -1
870     nameColumn = -1
871     quantityColumn = -1
872     For r = 0 To rowCount - 1
873         For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
875             cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
876             If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
877                 header = r
878                 quantityColumn = c
            End If
        Next c
    Next r
882     If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
883     For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
885         cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
886         If Len(headerText) > 0 Then headerText = headerText & " | "
887         headerText = headerText & cell
888         If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
890     If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
891     count = rowCount - 1
892     If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
893     ReDim names(count - 1)
894     ReDim quantities(count - 1)
895     ReDim used(count - 1)
896     i = 0
897     For r = 0 To rowCount - 1
898         If r <> header Then
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
900             names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
902             quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
903             If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
904             quantities(i) = CLng(quantityText)
905             If Len(got) > 0 Then got = got & ", "
906             got = got & names(i) & " " & CStr(quantities(i))
907             i = i + 1
        End If
    Next r
910     For k = 0 To UBound(rows)
911         matched = False
912         For i = 0 To count - 1
913             If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
914                 used(i) = True
915                 matched = True
916                 Exit For
            End If
        Next i
919         If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
921     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
928     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
930     values = sheetObject.GetProperties2()
931     If Err.Number <> 0 Then
932         Err.Clear
933         Exit Function
    End If
935     On Error GoTo 0
936     If Not IsArray(values) Then Exit Function
937     first = LBound(values)
938     If UBound(values) - first < 6 Then Exit Function
939     same = False
940     If UBound(values) - first >= 7 Then same = values(first + 7)
941     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
947     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
949     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
950     If found = wanted Then Exit Sub
951     mitigation = "drawing-" & what & "-set"
952     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
954     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
956     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
957     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
958     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
959     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
964     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
966     Set sheetObject = drawingInterface.GetCurrentSheet()
967     Require sheetObject, "The new drawing has no current sheet"
968     Set packageSheetObject = sheetObject
969     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
970     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
971     properties = PackageSheetProperties(sheetObject)
972     If paper >= 0 Then
973         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
974         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
975         If CLng(properties(0)) <> paper Then
976             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
979             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
980             properties = PackageSheetProperties(sheetObject)
981             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
982             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
983             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
986     If Not IsEmpty(properties) Then
987         packageSheetW = CDbl(properties(5))
988         packageSheetH = CDbl(properties(6))
    End If
990     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
992     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
993     packageRatioN = numerator
994     packageRatioD = denominator
995     properties = PackageSheetProperties(sheetObject)
996     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
998         RecordMitigation "drawing-sheet-scale-from-views", True, True
999         packageScalePending = True
1000         text = "unknown"
    Else
1002         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
1003         text = CStr(CBool(properties(4)))
    End If
1005     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
1011     wanted = packageRatioN / packageRatioD
1012     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1014     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
1016         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
1018         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1020         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
1022         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
1023         If ownD = 0 Then
1024             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
1026             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
1029     If packageScalePending Then
1030         packageScalePending = False
1031         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
1038     doc.ClearSelection2 True
1039     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
1041     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
1042     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
1044     doc.ClearSelection2 True
1045     PackageCheckScale created, what, ownN, ownD
1046     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
1051     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
1053     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
1055     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
1057     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
1059     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
1060     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
1062     doc.ClearSelection2 True
1063     PackageCheckScale created, what, 0#, 0#
1064     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
1069     On Error Resume Next
1070     PackageViewAxis = ViewDrop(view)
1071     If Err.Number <> 0 Then
1072         PackageViewAxis = -1
1073         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
1078     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
1083     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1085     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
1087     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
1089     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1091     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
1098     matrix = view.ModelToViewTransform.ArrayData
1099     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
1103     If PackageViewAxis(view) <> axisIndex Then Exit Function
1104     If signValue <> 0 Then
1105         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
1107     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
1112     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
1113     found = PackageViewAxis(created)
1114     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
1117     matrix = created.ModelToViewTransform.ArrayData
1118     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
1119     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
1120     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
1121     Set packageViews("base") = created
1122     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
1124     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
1129     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
1130     found = PackageViewAxis(created)
1131     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
1133         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1135         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
1136         PackageDeleteView created
1137         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
1138         found = PackageViewAxis(created)
1139         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
1140         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
1142     Set packageViews(direction) = created
1143     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1145     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
1150     If numerator * packageRatioD <> denominator * packageRatioN Then
1151         ownN = numerator
1152         ownD = denominator
    End If
1154     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
1156     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
1157     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
1158     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
1160     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
1166     On Error Resume Next
1167     Set PackageTryPlan = DimensionPlan(records, first, second)
1168     failureNumber = Err.Number
1169     failure = Err.Description
1170     Err.Clear
1171     On Error GoTo 0
1172     If failureNumber <> 0 Then
1173         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
1174         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
1182     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
1184         If plan(k).Exists("rung") Then
1185             PackageRung = plan(k)("rung")
1186             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
1194     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
1196     Set display = view.GetFirstDisplayDimension5()
1197     Do While Not display Is Nothing
1198         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
1200         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
1203     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
1204     failure = Err.Number
1205     Err.Clear
1206     On Error GoTo 0
1207     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
1213     index = packageDimCount
1214     packageDimCount = packageDimCount + 1
1215     If index = 0 Then
1216         ReDim packageValues(0)
    Else
1218         ReDim Preserve packageValues(index)
    End If
1220     packageValues(index) = valueMm
1221     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
1222     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
1223     labels = Split(packageOrder, ",")
1224     For k = 0 To UBound(labels)
1225         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
1227         If Not packageRecords.Exists(key) Then
1228             Set activeView = packageViews(key)
1229             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents, PackageModelName())
1230             packageDrops(key) = drop
1231             packageSpaces(key) = spaceName
        End If
1233         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
1234         If Not plan Is Nothing Then
1235             chosen = key
1236             Exit For
        End If
    Next k
1239     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1240     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
1242     outline = activeView.GetOutline()
1243     rung = PackageRung(plan)
1244     If Len(rung) > 0 Then RecordMitigation rung, True, True
1245     On Error Resume Next
1246     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1247     failureNumber = Err.Number
1248     failure = Err.Description
1249     Err.Clear
1250     On Error GoTo 0
1251     If failureNumber <> 0 Then
1252         found = InStr(1, failure, "measured ", vbTextCompare)
1253         stopAt = 0
1254         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1256         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1257             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1259         Err.Raise failureNumber, , failure
    End If
1261     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1262     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
1266         For k = 1 To plan.Count
1267             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
1270         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1271         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
1274     For k = 0 To plan.Count - 1
1275         If k > 0 Then text = text & " + "
1276         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
1279     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1286     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1287     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1288     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1289     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1290     For a = 0 To 1
1291         For b = 0 To 1
1292             For c = 0 To 1
1293                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1294                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1298     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1304     first = LBound(matrix)
1305     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1306     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1307     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
1319     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
1321     matrix = source.ModelToViewTransform.ArrayData
1322     For i = 0 To 2
1323         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
1326     outline = source.GetOutline()
1327     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1328     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1329     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1330     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1331     If PackageBoxFits(matrix, outline) Then
1332         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1336         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
1338         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1339         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1340         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1341         matrix = fitted
1342         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1344     For side = 0 To 1
1345         For i = 0 To 2
1346             point(i) = middle(i)
        Next i
1348         point(cutAxis) = coordinate * 0.001
1349         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1350         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1352     If vertical Then
1353         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1354         firstX = endPoint(0)(0)
1355         secondX = endPoint(0)(0)
1356         firstY = bottomEdge - SECTION_MARGIN
1357         secondY = topEdge + SECTION_MARGIN
    Else
1359         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1360         firstX = leftEdge - SECTION_MARGIN
1361         secondX = rightEdge + SECTION_MARGIN
1362         firstY = endPoint(0)(1)
1363         secondY = endPoint(0)(1)
    End If
1365     placeX = fractionX * packageSheetW
1366     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
1368     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
1370     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1372     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
1374     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1375     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1377     readText = ""
1378     On Error Resume Next
1379     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
1381     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
1383     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
1385     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1386     If Err.Number <> 0 Then
1387         readText = ""
1388         Err.Clear
    End If
1390     On Error GoTo 0
1391     If Len(readText) = 0 Then
1392         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1394         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1397     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1399         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1401         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
1403         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1405         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1406         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
1409     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1410     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1412     doc.ClearSelection2 True
1413     PackageCheckScale created, "section", 0#, 0#
1414     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
1416     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
1418     Set sectionData = created.GetSection()
1419     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
1421     labelText = CStr(sectionData.GetLabel())
1422     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1423     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
1425     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1431     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1432     If Len(listing) = 0 Then listing = "no dimensions"
1433     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1439     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
1441     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
1443     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
1445     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1446         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1448     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1454     shown = False
1455     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
1457     Set titleBlock = packageSheetObject.TitleBlock
1458     If Err.Number <> 0 Then
1459         Err.Clear
1460         Set titleBlock = Nothing
    End If
1462     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1464         notes = titleBlock.GetNotes()
1465         If Err.Number <> 0 Then
1466             Err.Clear
1467             notes = Empty
        End If
    End If
1470     On Error GoTo 0
1471     If Not titleBlock Is Nothing Then
1472         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1474         For Each key In packageTitle.Keys
1475             found = False
1476             If IsArray(notes) Then
1477                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1479                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1482             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1486     For Each key In packageTitle.Keys
1487         If Len(names) > 0 Then names = names & ", "
1488         names = names & CStr(key)
    Next key
1490     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1492         RecordMitigation "title-block-property-only", True, True
1493         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1494         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1496         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1501     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1505     Select Case index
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
1520     Select Case index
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
1536     PackageExtension = ".sldprt"
1537     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1543     PackageDocType = swDocPART
1544     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1549     Select Case index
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
1564     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1569     Select Case index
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
1584     Select Case index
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
1599     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1600     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1601     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1602     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1603     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1604     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1605     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1606     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1607     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1608     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1609     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1610     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1614     PackageProperty "Title", "F04a drawing"
1615     PackageProperty "DrawnBy", "Fixture Builder"
1616     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1620     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1621     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1622     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1623     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1624     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1625     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1626     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1627     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1628     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1629     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1630     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1634     PackageProperty "Title", "D04a drawing"
1635     PackageProperty "DrawnBy", "Fixture Builder"
1636     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1640     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1641     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1642     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1643     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1644     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1645     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1646     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1647     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1648     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1649     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1650     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1651     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1655     PackageProperty "Title", "D06a drawing"
1656     PackageProperty "DrawnBy", "Fixture Builder"
1657     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1661     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1662     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1663     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1664     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1665     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1666     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1667     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1668     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1669     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1670     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1671     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1672     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1676     PackageProperty "Title", "P03a drawing"
1677     PackageProperty "DrawnBy", "Fixture Builder"
1678     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1682     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1683     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1684     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1685     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1686     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1687     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1688     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1689     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1690     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1691     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1692     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1693     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1697     PackageProperty "Title", "P03b drawing"
1698     PackageProperty "DrawnBy", "Fixture Builder"
1699     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1703     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1704     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1705     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1706     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1707     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1708     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1709     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1710     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1711     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1712     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1713     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1714     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1715     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1719     PackageProperty "Title", "P07a drawing"
1720     PackageProperty "DrawnBy", "Fixture Builder"
1721     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1725     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1726     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1727     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1728     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1729     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1730     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1731     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1732     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1733     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1734     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1735     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1739     PackageProperty "Title", "P08a drawing"
1740     PackageProperty "DrawnBy", "Fixture Builder"
1741     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1745     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1746     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1747     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1748     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1749     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1750     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1751     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1752     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1753     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1754     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1755     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1756     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1760     PackageProperty "Title", "P06a drawing"
1761     PackageProperty "DrawnBy", "Fixture Builder"
1762     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1766     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1767     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1768     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1769     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1770     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1771     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1772     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1773     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1774     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1775     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1776     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1777     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1781     PackageProperty "Title", "P06b drawing"
1782     PackageProperty "DrawnBy", "Fixture Builder"
1783     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
1787     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
1788     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
1789     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1790     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1791     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1792     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1793     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1794     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
1795     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
1796     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1797     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
1798     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
1799     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
1803     PackageProperty "Title", "F10a drawing"
1804     PackageProperty "DrawnBy", "Fixture Builder"
1805     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
1809     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1" Or Len(Trim$(Environ$("SESSIONNAME"))) = 0 Or LCase$(Trim$(Environ$("SESSIONNAME"))) = "services")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
1815     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
1817     parent = fs.GetParentFolderName(path)
1818     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
1820     fs.CreateFolder path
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
1834     On Error Resume Next
1835     If variable = "MYDOCUMENTS" Then
1836         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
1838         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
1839         If value = "%" & variable & "%" Then value = ""
    End If
1841     If Err.Number <> 0 Then value = ""
1842     Err.Clear
1843     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
1848     pub = Replace(EnvText("PUBLIC"), "/", "\")
1849     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
1850         pub = Left$(pub, Len(pub) - 1)
    Loop
1852     If Len(pub) = 0 Then
1853         result = "C:\FixtureBuilder"
    Else
1855         result = pub & "\Documents\FixtureBuilder"
    End If
1857     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
1861     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
1869     inside = (Len(user) >= 3)
1870     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
1871     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
1875     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
1881     If Len(needle) > 0 Then
1882         pos = InStr(1, text, needle, vbBinaryCompare)
1883         Do While pos > 0 And Not found
1884             before = ""
1885             after = ""
1886             If pos > 1 Then before = Mid$(text, pos - 1, 1)
1887             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
1888             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
1889             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
1892     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
1897     If Len(needle) > 0 Then hit = (part = needle)
1898     If Len(needle) > 0 And Not hit Then
1899         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
1901     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
1906     p = LCase$(Replace(Trim$(path), "/", "\"))
1907     Do While Len(p) > 0 And Right$(p, 1) = "\"
1908         p = Left$(p, Len(p) - 1)
    Loop
1910     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
1914     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
1919     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
1920     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
1924     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
1931     t = Trim$(path)
1932     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
1942     p = NormalPath(path)
1943     profile = NormalPath(EnvText("USERPROFILE"))
1944     names(0) = LCase$(EnvText("USERNAME"))
1945     names(1) = LeafOf(profile)
1946     machines(0) = LCase$(EnvText("COMPUTERNAME"))
1947     machines(1) = LCase$(EnvText("USERDOMAIN"))
1948     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
1949     roots(0) = NormalPath(EnvText("OneDrive"))
1950     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
1951     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
1952     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
1953     parts = Split(p, "\")
1954     If identity Then
1955         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
1957     If Len(why) = 0 And identity Then
1958         For k = 0 To 3
1959             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
1962     If Len(why) = 0 And identity Then
1963         For k = 0 To 1
1964             If Len(names(k)) > 0 Then
1965                 For i = 0 To UBound(parts)
1966                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
1971     If Len(why) = 0 And identity Then
1972         For k = 0 To 2
1973             For i = 0 To UBound(parts)
1974                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
1978     If Len(why) = 0 And identity Then
1979         For i = 0 To UBound(parts)
1980             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
1983     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
1984     If Len(why) = 0 Then
1985         For i = 0 To UBound(parts) - 1
1986             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
1991     If Len(why) = 0 Then
1992         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
1994     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
1999     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
2000     If Len(why) = 0 Then
2001         PersonalPathReason = ""
    Else
2003         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
2009     why = PersonalWhy(path, True)
2010     If Len(why) = 0 Then
2011         PersonalTemplateReason = ""
    Else
2013         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
2021     For i = 1 To Len(text)
2022         ch = Mid$(text, i, 1)
2023         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
2024         result = result & ch
    Next i
2026     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
2031     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
2037     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
2043     result = text
2044     If Len(needle) > 0 Then
2045         If NameInsideComponents(LCase$(needle)) Then
2046             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
2047             result = regex.Replace(result, "$1" & marker)
        Else
2049             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
2050             result = regex.Replace(result, "$1" & marker)
        End If
    End If
2053     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
2064     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
2065     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
2066     result = text
2067     Set regex = CreateObject("VBScript.RegExp")
2068     regex.Global = True
2069     regex.IgnoreCase = True
2070     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2071     result = regex.Replace(result, "$1<user>$2<path>")
2072     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
2073     result = regex.Replace(result, "$1<user>")
2074     roots(0) = EnvText("USERPROFILE")
2075     roots(1) = EnvText("OneDrive")
2076     roots(2) = EnvText("OneDriveCommercial")
2077     roots(3) = EnvText("MYDOCUMENTS")
2078     roots(4) = EnvText("OneDriveConsumer")
2079     For k = 0 To 4
2080         If Len(roots(k)) > 0 Then
2081             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2082             result = regex.Replace(result, "<user>$1<path>")
2083             regex.Pattern = RootPattern(roots(k))
2084             result = regex.Replace(result, "<user>")
        End If
    Next k
2087     names(0) = EnvText("USERNAME")
2088     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2090     If Len(names(1)) > Len(names(0)) Then
2091         swap = names(0)
2092         names(0) = names(1)
2093         names(1) = swap
    End If
2095     machines(0) = EnvText("COMPUTERNAME")
2096     machines(1) = EnvText("USERDOMAIN")
2097     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2098     For k = 0 To 1
2099         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2101     For k = 0 To 2
2102         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2104     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2105     result = regex.Replace(result, "$1<share>")
2106     PrivacyScrub = result
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2111     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2117     On Error Resume Next
2118     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
2120     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
2122     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2123     If Err.Number <> 0 Then ZipReady = False
2124     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2130     On Error Resume Next
2131     Set fs = CreateObject("Scripting.FileSystemObject")
2132     If fs.FileExists(errorFile) Then
2133         Set stream = fs.OpenTextFile(errorFile, 1)
2134         text = stream.ReadAll
2135         stream.Close
    End If
2137     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2138     If Len(text) > 300 Then text = Left$(text, 300)
2139     If Len(text) = 0 Then text = "no error text"
2140     ZipErrorHead = PrivacyScrub(text)
2141     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2147     On Error Resume Next
2148     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2150     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2152     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2153     Err.Clear
End Sub

Private Sub ScanTempRemove(ByVal tempDir As String)
    ' The per-run scan folder under the Windows temp folder holds only files the scan wrote: remove them, then the empty folder.
    ' Never a recursive folder delete; an error here is left to the caller's Err check.
    Dim fs As Object
2160     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempRemove FolderExists"
2162     If Not fs.FolderExists(tempDir) Then Exit Sub
    stepLabel = currentIdentity & ": ScanTempRemove GetFolder"
2164     If fs.GetFolder(tempDir).Files.Count > 0 Then fs.DeleteFile fs.BuildPath(tempDir, "*"), True
2165     RmDir tempDir
End Sub

Private Function ScanTempInFolder(ByVal folder As String) As Boolean
    Dim fs As Object, item As Object
2170     On Error GoTo Failed
2171     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
2173     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
2175         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    Next item
    stepLabel = currentIdentity & ": ScanTempInFolder GetFolder"
2178     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": ScanTempInFolder Name"
2180         If LCase$(Left$(item.Name, 12)) = "fixturescan-" Then ScanTempInFolder = True: Exit Function
    stepLabel = currentIdentity & ": ScanTempInFolder Path"
2182         If ScanTempInFolder(item.Path) Then ScanTempInFolder = True: Exit Function
    Next item
2184     Exit Function
Failed:
2186     ScanTempInFolder = True
End Function

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
2193     ZipRemoveOld folder
2194     quotedFolder = Replace(folder, "'", "''")
2195     quotedZip = Replace(folder & ".zip", "'", "''")
2196     quotedError = Replace(errorFile, "'", "''")
2197     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
2201     code = CreateObject("WScript.Shell").Run(command, 0, True)
2202     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
2204     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2212     On Error GoTo Failed
2213     zipPath = folder & ".zip"
2214     Set fs = CreateObject("Scripting.FileSystemObject")
2215     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
2217     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
2219     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
2221     stream.Close
2222     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2224     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2226     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2228     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
2230     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2231     started = Now
2232     lastSize = -1
2233     Do While DateDiff("s", started, Now) < 120
2234         pause = Timer + 0.25
2235         Do While Timer >= pause - 0.25 And Timer < pause
2236             DoEvents
        Loop
2238         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
2240         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
2242         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
2244             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2245             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
2247                 If innerSpace.Items.Count >= wanted And size > 22 Then
2248                     If size = lastSize Then steady = steady + 1 Else steady = 0
2249                     If steady >= 8 Then
2250                         complete = True
2251                         Exit Do
                    End If
                End If
            End If
        End If
2256         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2259     ZipWithShell = complete And ZipReady(zipPath)
2260     Exit Function
Failed:
2262     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2268     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
2270         If mitigations.Exists(CStr(itemName)) Then
2271             If Len(text) > 0 Then text = text & " "
2272             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2275     ZipMitigationLine = "mitigations: " & text
End Function

Private Function PrivateRunExtra(ByVal folder As String) As String
    ' "" when the folder holds exactly the files a personal run may zip (results.json, FixtureDrawings.log) and no subfolder; else the other names
    ' (names only), or "a folder that could not be listed".
    Dim fs As Object, item As Object, names As String, leaf As String
2282     On Error GoTo unreadable
2283     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2285     For Each item In fs.GetFolder(folder).Files
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2287         leaf = LCase$(CStr(item.Name))
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2289         If leaf <> "results.json" And leaf <> "fixturedrawings.log" Then names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name)
    Next item
    stepLabel = currentIdentity & ": PrivateRunExtra GetFolder"
2292     For Each item In fs.GetFolder(folder).SubFolders
    stepLabel = currentIdentity & ": PrivateRunExtra Name"
2294         names = names & IIf(Len(names) > 0, ", ", "") & CStr(item.Name) & " (a folder)"
    Next item
2296     PrivateRunExtra = names
2297     Exit Function
unreadable:
2299     PrivateRunExtra = "a folder that could not be listed"
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String, extra As String
2308     zipPath = folder & ".zip"
2309     errorFile = folder & "-zip-error.txt"
2310     On Error Resume Next
2311     ZipRemoveOld folder
    ' A personal run (the drawings package, after OK): every drawing is private and was moved out, so the folder must hold exactly results.json and
    ' FixtureDrawings.log. Checked before every zip route (both Compress-Archive tries and the Shell.Application fallback zip the whole folder):
    ' anything else there, or a folder that cannot be listed, means no zip.
2315     If ScanTempInFolder(folder) Then
2316         AppendLog folder, "setup", "zip", 0, 0, "zip refused: scan temp in output folder"
2317         Exit Function
    End If
2319     If Len(privateStuck) > 0 Then Exit Function
2320     If privateRun And Not namesAllowed Then
2321         extra = PrivateRunExtra(folder)
2322         If Len(extra) > 0 Then
2323             AppendLog folder, "setup", "zip", 0, 0, "zip: not made: on a personal run the folder may hold only results.json and FixtureDrawings.log; it also holds " & extra
2324             privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & extra
2325             MakeZip = False
2326             Exit Function
        End If
    End If
2329     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
2330     Err.Clear
2331     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
2332     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
2334     app.CloseAllDocuments True
2335     Err.Clear
2336     If ZipPowerShell(folder, errorFile) Then
2337         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
2338         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
2339         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
2340         MakeZip = True: Exit Function
    End If
2342     Err.Clear
2343     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
2344     RecordMitigation "zip-shell-application", True, True
2345     If ZipWithShell(folder) Then
2346         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
2347         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
2348         MakeZip = True
    Else
2350         Err.Clear
2351         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
2353     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
2358     needle = """status"":" & Quote(status) & ",""error"""
2359     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
2365     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
2366     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
2371     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
2373     TryTopologySelect = topology.Select4(appendSelection, data)
2374     Exit Function
Failed:
2376     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
2381     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
2382     mitigations(itemName) = mitigations(itemName) + 1
2383     If primaryFailed Then
2384         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
2385         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
2386         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
2392     For Each itemName In mitigations.Keys
2393         If Len(entries) > 0 Then entries = entries & " "
2394         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
2395         If primaryFailures.Exists(itemName) Then
2396             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2399     If Len(entries) = 0 Then entries = "none"
2400     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
2405     For Each itemName In mitigations.Keys
2406         If Len(entries) > 0 Then entries = entries & ","
2407         counts = "{""count"":" & CStr(mitigations(itemName))
2408         If primaryFailures.Exists(itemName) Then
2409             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
2411         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
2413     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
2418     Set fs = CreateObject("Scripting.FileSystemObject")
2419     If Len(tried) > 0 Then tried = tried & "; "
2420     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
2422     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
2429     Set fs = CreateObject("Scripting.FileSystemObject")
2430     Select Case kind
        Case "part"
2432             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
2434             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
2436             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
2438     If Len(override) > 0 Then
2439         candidate = TryTemplate(override, tried)
2440         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2443     defaultTemplate = app.GetUserPreferenceStringValue(preference)
2444     If Len(defaultTemplate) > 0 Then
2445         candidate = TryTemplate(defaultTemplate, tried)
2446         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2449     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
2451     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2453     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2455     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2457     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2459     extension = fs.GetExtensionName(filename)
2460     For Each folder In Split(folders, ";")
2461         folder = Trim$(CStr(folder))
2462         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2464             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
2465             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2467             match = fs.BuildPath(folder, "*." & extension)
2468             If Len(tried) > 0 Then tried = tried & "; "
2469             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
2471             If fs.FolderExists(folder) Then
2472                 match = Dir$(match)
2473                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2475                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
2476                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
2477                     match = Dir$()
                Loop
            End If
        End If
    Next folder
2482     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
2486     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
2492     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
2493     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
2494     ExportGuard path
2495     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
2500     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
2502     ext = LCase$(fs.GetExtensionName(path))
2503     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
2505     If Not fs.FileExists(path) Then Exit Sub
2506     On Error Resume Next
2507     If ext = "dxf" Then
2508         text = SweepRead(path)
2509         If Err.Number = 0 Then
2510             cleaned = PrivacyScrub(text)
2511             If cleaned <> text Then SweepWrite path, cleaned
        End If
    Else
2514         problem = PdfGuard(path)
    End If
2516     If Err.Number <> 0 Then
2517         problem = "could not be checked"
2518         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
2520     Err.Clear
2521     On Error GoTo 0
2522     If Len(problem) > 0 Then
2523         If ext = "pdf" Then
2524             privateKept = True
2525             pdfPrivateReason = problem
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
2527             NameHold fs.GetFileName(path), problem
2528             AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & problem & "; held for the final privacy decision"
2529             Exit Sub
        End If
2531         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
2532         stepLabel = currentIdentity & ": pdf privacy check"
2533         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Sub NameHold(ByVal leaf As String, ByVal reason As String, Optional ByVal rawNames As String = "")
2538     If nameHolds Is Nothing Then Set nameHolds = CreateObject("Scripting.Dictionary")
2539     If nameHolds.Exists(leaf) Then
2540         If InStr(CStr(nameHolds(leaf)), reason) = 0 Then nameHolds(leaf) = CStr(nameHolds(leaf)) & "; " & reason
    Else
2542         nameHolds(leaf) = reason
    End If
2544     If nameFound Is Nothing Then Set nameFound = CreateObject("Scripting.Dictionary")
2545     If Len(rawNames) = 0 Then rawNames = NameValues(reason)
2546     If nameFound.Exists(leaf) Then
2547         If Len(rawNames) > 0 And InStr(CStr(nameFound(leaf)), rawNames) = 0 Then nameFound(leaf) = CStr(nameFound(leaf)) & IIf(Len(CStr(nameFound(leaf))) > 0, ", ", "") & rawNames
    Else
2549         nameFound(leaf) = rawNames
    End If
End Sub

Private Function PersonalNameList(ByVal path As String) As String
    Dim regex As Object, item As Object, words As Variant, word As Variant, result As String, data As String
2555     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": PersonalNameList Global"
2557     regex.Global = True
    stepLabel = currentIdentity & ": PersonalNameList IgnoreCase"
2559     regex.IgnoreCase = True
    stepLabel = currentIdentity & ": PersonalNameList Pattern"
2561     regex.Pattern = "(^|[\\/])Users[\\/]([^\\/]+)"
    stepLabel = currentIdentity & ": PersonalNameList Execute"
2563     For Each item In regex.Execute(path)
    stepLabel = currentIdentity & ": PersonalNameList SubMatches"
2565         word = CStr(item.SubMatches(1))
2566         If InStr("|public|default|all users|shared|", "|" & LCase$(CStr(word)) & "|") = 0 Then result = CStr(word)
    Next item
2568     data = AsciiLower(BytesAsLatin1(path, "utf-8"))
2569     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2570     For Each word In words
2571         If Len(CStr(word)) > 0 Then
2572             If NeedleInBytes(data, AsciiLower(BytesAsLatin1(CStr(word), "utf-8")), False, NameInsideComponents(LCase$(CStr(word)))) Then
2573                 If InStr(1, result, CStr(word), vbTextCompare) = 0 Then result = result & IIf(Len(result) > 0, ", ", "") & CStr(word)
            End If
        End If
    Next word
2577     PersonalNameList = result
End Function

Private Function NameValues(ByVal reason As String) As String
    Dim words As Variant, kinds As Variant, k As Long, result As String, seen As Object
2582     Set seen = CreateObject("Scripting.Dictionary")
2583     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2584     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2585     For k = 0 To 4
2586         If Len(CStr(words(k))) > 0 And InStr(reason, CStr(kinds(k))) > 0 Then
2587             If Not seen.Exists(CStr(words(k))) Then
2588                 seen.Add CStr(words(k)), True
2589                 If Len(result) > 0 Then result = result & ", "
2590                 result = result & CStr(words(k))
            End If
        End If
    Next k
2594     NameValues = result
End Function

Private Function PlainPlace(ByVal reason As String) As String
    Dim note As Variant, parts As Variant, where As String, kinds As String, place As String
    Dim labels As String, joined As String, values As Variant, k As Long, result As String, seen As Object
2600     Set seen = CreateObject("Scripting.Dictionary")
2601     For Each note In Split(reason, "; ")
2602         parts = Split(CStr(note), " held ", 2)
2603         where = parts(0): kinds = ""
2604         If UBound(parts) > 0 Then kinds = " / " & parts(1) & " / "
2605         Select Case where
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
2616         labels = ""
2617         If InStr(kinds, " / user name / ") > 0 Then labels = labels & "|your name"
2618         If InStr(kinds, " / profile folder / ") > 0 Then labels = labels & "|your profile folder name"
2619         If InStr(kinds, " / computer name / ") > 0 Then labels = labels & "|computer name"
2620         If InStr(kinds, " / domain / ") > 0 Then labels = labels & "|domain name"
2621         If InStr(kinds, " / logon server / ") > 0 Then labels = labels & "|logon server name"
2622         joined = ""
2623         If Len(labels) > 0 Then
2624             values = Split(Mid$(labels, 2), "|")
2625             For k = 0 To UBound(values)
2626                 If k > 0 Then
2627                     If k = UBound(values) Then
2628                         joined = joined & " and "
                    Else
2630                         joined = joined & ", "
                    End If
                End If
2633                 joined = joined & values(k)
            Next k
        End If
2636         If Len(joined) > 0 And joined <> "your name" Then place = place & ": " & joined
    stepLabel = currentIdentity & ": PlainPlace Exists"
2638         If Not seen.Exists(place) Then
    stepLabel = currentIdentity & ": PlainPlace Add"
2640             seen.Add place, True
2641             If Len(result) > 0 Then result = result & "; "
2642             result = result & place
        End If
    Next note
2645     PlainPlace = result
End Function

Private Sub NameFinish(ByVal folder As String)
    Dim tail As String, rowPos As Long, mitigationPos As Long, activeCount As Long, rowAllowed As Boolean
    Dim fs As Object, key As Variant, listing As String, count As Long, answer As Long, regex As Object, rows As Object, row As Object, leafRx As Object, leaf As Object, held As Boolean, prefix As String, updated As String, target As String, reason As String, destination As String, number As Long, moves As Object, movedKey As Variant
2651     Set fs = CreateObject("Scripting.FileSystemObject")
2652     namesAllowed = False
2653     If nameHolds Is Nothing Then Exit Sub
2654     For Each key In nameHolds.Keys
2655         If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then
2656             activeCount = activeCount + 1
2657             If Len(CStr(nameFound(key))) > 0 Then
2658                 count = count + 1
2659                 If count <= 15 Then listing = listing & CStr(key) & ": " & CStr(nameFound(key)) & " (" & PlainPlace(CStr(nameHolds(key))) & ")" & vbCrLf
            End If
        End If
    Next key
2663     If activeCount = 0 Then Exit Sub
2664     If count > 15 Then listing = listing & "+" & CStr(count - 15) & " more" & vbCrLf
    ' This one window deliberately displays names. No name list goes through a log or result writer.
2666     If count > 0 And Not IsUnattended() Then answer = CreateObject("WScript.Shell").Popup("These files still contain your name as SolidWorks wrote it:" & vbCrLf & listing & vbCrLf & "OK: Keep my name in these files. They go into the zip. They may be published in the public domain with your name in them, and that can't be undone after upload." & vbCrLf & "Cancel: keep them out of the zip, in the -private folder next to it (not deleted).", 120, "SolidWorks fixtures", vbOKCancel + vbDefaultButton2 + vbInformation)
2667     If answer = -1 Then AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: no answer in 120 s, kept private"
2668     namesAllowed = (answer = vbOK)
2669     listing = ""
2670     For Each key In nameHolds.Keys
2671         If fs.FileExists(fs.BuildPath(folder, CStr(key))) And Len(CStr(nameFound(key))) > 0 Then listing = listing & IIf(Len(listing) > 0, ", ", "") & CStr(key)
    Next key
2673     If count > 0 Then
2674         If namesAllowed Then
2675             AppendLog folder, "setup", "name opt-in", 0, 0, "name opt-in: allowed for " & CStr(count) & " file(s); " & listing
        Else
2677             AppendLog folder, "setup", "name opt-in", 0, 0, "not allowed, " & CStr(count) & " file(s) kept private; " & listing
        End If
    End If
2680     Set regex = CreateObject("VBScript.RegExp")
2681     regex.Global = True
2682     regex.Pattern = "\{""id"":""([^""]+)"",""status"":""ok"",""error"":""[^""]*"",""files"":\[[^\]]*\]"
2683     Set rows = regex.Execute(resultRows)
2684     Set leafRx = CreateObject("VBScript.RegExp")
2685     leafRx.Global = True
2686     leafRx.Pattern = """([^""]+)"""
2687     For Each row In rows
2688         prefix = row.Value
2689         listing = Mid$(prefix, InStr(prefix, """files"":") + 8)
2690         held = False
2691         rowAllowed = namesAllowed
2692         reason = ""
2693         For Each leaf In leafRx.Execute(listing)
2694             key = CStr(leaf.SubMatches(0))
2695             If nameHolds.Exists(key) Then
2696                 held = True
2697                 If InStr(reason, CStr(nameHolds(key))) = 0 Then reason = reason & IIf(Len(reason) > 0, "; ", "") & CStr(nameHolds(key))
2698                 If Len(CStr(nameFound(key))) = 0 Then rowAllowed = False
            End If
        Next leaf
2701         If held Then
2702             If rowAllowed Then
2703                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept as written: the volunteer allowed their name (pdf " & reason & ")"
2704                 RecordMitigation "name-allowed", False, True
2705                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "mitigations: name-allowed=1"
2706                 rowPos = InStr(resultRows, prefix)
2707                 mitigationPos = InStr(rowPos + Len(prefix), resultRows, """mitigations"":{") + Len("""mitigations"":{")
2708                 If mitigationPos > Len("""mitigations"":{") Then
2709                     tail = Mid$(resultRows, mitigationPos)
2710                     resultRows = Left$(resultRows, mitigationPos - 1) & """name-allowed"":{""count"":1}" & IIf(Left$(tail, 1) = "}", "", ",") & tail
                End If
            Else
2713                 On Error GoTo MoveFailed
2714                 Set moves = Nothing
2715                 target = folder & "-private"
2716                 If Not fs.FolderExists(target) Then fs.CreateFolder target
2717                 Set moves = CreateObject("Scripting.Dictionary")
2718                 updated = prefix
2719                 For Each leaf In leafRx.Execute(listing)
2720                     key = CStr(leaf.SubMatches(0))
2721                     destination = fs.BuildPath(target, CStr(key))
2722                     number = 2
2723                     Do While fs.FileExists(destination)
2724                         destination = fs.BuildPath(target, fs.GetBaseName(CStr(key)) & " (" & CStr(number) & ")." & fs.GetExtensionName(CStr(key)))
2725                         number = number + 1
                    Loop
2727                     fs.MoveFile fs.BuildPath(folder, CStr(key)), destination
2728                     moves.Add CStr(key), destination
2729                     updated = Replace(updated, Quote(CStr(key)), Quote(fs.GetFileName(destination) & " (kept in " & fs.GetFileName(target) & ", in the shared Public Documents folder, which other users of this computer can read; not in the zip and not published)"))
                Next leaf
2731                 updated = Replace(updated, "{""id"":", "{""private"":true,""id"":")
2732                 resultRows = Replace(resultRows, prefix, updated)
2733                 AppendLog folder, CStr(row.SubMatches(0)), "option", 0, 0, "kept private: the pdf " & reason & "; moved to " & fs.GetFileName(target) & "; not in the zip and not published"
2734                 NamePrivateCount CStr(row.SubMatches(0))
            End If
        End If
NameNextRow:
2738         On Error GoTo 0
    Next row
2740     For Each key In nameHolds.Keys
2741         If Not namesAllowed Or Len(CStr(nameFound(key))) = 0 Then
2742             If fs.FileExists(fs.BuildPath(folder, CStr(key))) Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & CStr(key)
        End If
    Next key
2745     resultRows = Replace(resultRows, """name_opt_in"":false", """name_opt_in"":" & IIf(namesAllowed, "true", "false"))
2746     WriteUtf8 fs.BuildPath(folder, "results.json"), "[" & resultRows & "]"
2747     Exit Sub
MoveFailed:
2749     reason = Err.Description
2750     On Error Resume Next
2751     If Not moves Is Nothing Then
2752         For Each movedKey In moves.Keys
2753             fs.MoveFile CStr(moves(movedKey)), fs.BuildPath(folder, CStr(movedKey))
        Next movedKey
    End If
2756     On Error GoTo 0
2757     updated = Left$(prefix, InStr(prefix, Quote("files") & ":") + Len(Quote("files") & ":") - 1) & listing
2758     updated = Replace(updated, Quote("status") & ":" & Quote("ok"), Quote("status") & ":" & Quote("failed"))
2759     updated = Replace(updated, Quote("error") & ":" & Quote(""), Quote("error") & ":" & Quote("kept in place, not zipped: could not move to the -private folder (" & reason & ")"))
2760     resultRows = Replace(resultRows, prefix, updated)
2761     tail = NameCleanupFailed(fs, folder, listing, leafRx)
2762     If Len(tail) = 0 Then tail = "private move failed"
2763     If Len(tail) > 0 Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & tail
2764     Err.Clear
2765     Resume NameNextRow
End Sub

Private Function NameCleanupFailed(ByVal fs As Object, ByVal folder As String, ByVal listing As String, ByVal leafRx As Object) As String
    Dim leaf As Object, key As String, failed As String
2770     On Error Resume Next
2771     For Each leaf In leafRx.Execute(listing)
2772         key = CStr(leaf.SubMatches(0))
2773         If fs.FileExists(fs.BuildPath(folder, key)) Then failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2774         If Err.Number <> 0 Then
2775             failed = failed & IIf(Len(failed) > 0, ", ", "") & key
2776             Err.Clear
        End If
    Next leaf
2779     NameCleanupFailed = failed
End Function

Private Function PdfBigEndianHit(ByVal data As String, ByVal word As String, ByVal wholeWord As Boolean) As Boolean
    ' Swap only the short needle, not millions of file bytes; the zero byte belongs to the preceding BE character.
    Dim little As String, needle As String, i As Long, pos As Long, before As String, after As String
2785     little = BytesAsLatin1(word, "unicode")
2786     For i = 1 To Len(little) - 1 Step 2
2787         needle = needle & Mid$(little, i + 1, 1) & Mid$(little, i, 1)
    Next i
2789     needle = AsciiLower(needle)
2790     If Len(needle) = 0 Then Exit Function
2791     pos = InStr(1, data, needle, vbBinaryCompare)
2792     Do While pos > 0
2793         before = ""
2794         after = ""
2795         If pos > 2 Then
2796             If Mid$(data, pos - 2, 1) = ChrW(0) Then before = Mid$(data, pos - 1, 1)
        End If
2798         If pos + Len(needle) < Len(data) Then
2799             If Mid$(data, pos + Len(needle), 1) = ChrW(0) Then after = Mid$(data, pos + Len(needle) + 1, 1)
        End If
2801         If wholeWord Then
2802             If Not IsAsciiAlnum(before) And Not IsAsciiAlnum(after) Then PdfBigEndianHit = True: Exit Function
        Else
2804             If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then PdfBigEndianHit = True: Exit Function
        End If
2806         pos = InStr(pos + 1, data, needle, vbBinaryCompare)
    Loop
End Function

Private Function PdfKind(ByVal data As String) As String
    Dim words As Variant, kinds As Variant, k As Long, word As String, f As Variant, scan As String
2812     words = Array(EnvText("USERNAME"), LeafOf(Replace(EnvText("USERPROFILE"), "/", "\")), EnvText("COMPUTERNAME"), EnvText("USERDOMAIN"), Replace(EnvText("LOGONSERVER"), "\", ""))
2813     kinds = Array("user name", "profile folder", "computer name", "domain", "logon server")
2814     scan = AsciiLower(data)
2815     For k = 0 To 4
2816         word = CStr(words(k))
2817         If Len(word) > 0 Then
2818             For Each f In Array(word, LCase$(word), UCase$(word))
2819                 If NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "utf-8")), False, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(BytesAsLatin1(CStr(f), "unicode")), True, NameInsideComponents(LCase$(word))) Or NeedleInBytes(scan, AsciiLower(AnsiAsLatin1(CStr(f))), False, NameInsideComponents(LCase$(word))) Or PdfBigEndianHit(scan, CStr(f), NameInsideComponents(LCase$(word))) Then
2820                     If InStr(PdfKind, CStr(kinds(k))) = 0 Then PdfKind = PdfKind & IIf(Len(PdfKind) > 0, " / ", "") & CStr(kinds(k))
2821                     Exit For
                End If
            Next f
        End If
    Next k
End Function

Private Function PdfDecoded(ByVal value As String) As String
    Dim i As Long, c As String, result As String, digits As String, code As Long, k As Long
2830     i = 2
2831     Do While i < Len(value)
2832         c = Mid$(value, i, 1)
2833         If Left$(value, 1) = "<" Then
2834             If InStr("0123456789abcdefABCDEF", c) > 0 Then digits = digits & c
        ElseIf c = "\" Then
2836             i = i + 1
2837             c = Mid$(value, i, 1)
2838             If c >= "0" And c <= "7" Then
2839                 code = 0
2840                 k = 0
2841                 Do While i < Len(value) And k < 3
2842                     c = Mid$(value, i, 1)
2843                     If c < "0" Or c > "7" Then Exit Do
2844                     code = code * 8 + CLng(c)
2845                     i = i + 1
2846                     k = k + 1
                Loop
2848                 result = result & ChrW(code And 255)
2849                 i = i - 1
            Else
2851                 If c = vbCr Or c = vbLf Then
2852                     If c = vbCr And Mid$(value, i + 1, 1) = vbLf Then i = i + 1
                Else
2854                     If c = "n" Then c = vbLf
2855                     If c = "r" Then c = vbCr
2856                     If c = "t" Then c = vbTab
2857                     If c = "b" Then c = ChrW(8)
2858                     If c = "f" Then c = ChrW(12)
2859                     result = result & c
                End If
            End If
        Else
2863             result = result & c
        End If
2865         i = i + 1
    Loop
2867     If Left$(value, 1) = "<" Then
2868         If Len(digits) Mod 2 = 1 Then digits = digits & "0"
2869         For i = 1 To Len(digits) Step 2
2870             result = result & ChrW(CLng("&H" & Mid$(digits, i, 2)))
        Next i
    End If
2873     If Left$(result, 2) = ChrW(254) & ChrW(255) Then
2874         digits = ""
2875         For i = 3 To Len(result) - 1 Step 2
2876             digits = digits & Mid$(result, i + 1, 1) & Mid$(result, i, 1)
        Next i
2878         result = digits
    End If
2880     PdfDecoded = result
End Function

Private Function PdfInStream(ByVal data As String, ByVal pos As Long) As Boolean
    Dim start As Long, finish As Long
2885     start = InStrRev(Left$(data, pos), "stream" & vbLf)
2886     If start = 0 Then start = InStrRev(Left$(data, pos), "stream" & vbCr)
2887     Do While start > 1
2888         If Not IsAsciiAlnum(Mid$(data, start - 1, 1)) Then Exit Do
2889         finish = start - 1
2890         start = InStrRev(Left$(data, finish), "stream" & vbLf)
2891         If start = 0 Then start = InStrRev(Left$(data, finish), "stream" & vbCr)
    Loop
2893     If start > 0 Then
2894         finish = InStr(start, data, "endstream")
2895         PdfInStream = (finish = 0 Or pos < finish)
    End If
End Function

Private Function PdfNameDecoded(ByVal itemName As String) As String
    ' Decodes #xx escapes in a PDF name; the invalid-hex form keeps its # so it never matches a known key.
    Dim i As Long, result As String, code As String
2902     i = 1
2903     Do While i <= Len(itemName)
2904         code = Mid$(itemName, i + 1, 2)
2905         If Mid$(itemName, i, 1) = "#" And code Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
2906             result = result & ChrW(CLng("&H" & code))
2907             i = i + 3
        Else
2909             result = result & Mid$(itemName, i, 1)
2910             i = i + 1
        End If
    Loop
2913     PdfNameDecoded = result
End Function

Private Function PdfLiteralEnd(ByVal data As String, ByVal start As Long, ByVal limit As Long) As Long
    ' 1-based position of the ")" that closes the literal string opened at start (nested parentheses counted, backslash escapes skipped); 0 when it never closes.
    Dim depth As Long, i As Long, c As String
2919     i = start
2920     Do While i <= limit
2921         c = Mid$(data, i, 1)
2922         If c = "\" Then
2923             i = i + 1
        ElseIf c = "(" Then
2925             depth = depth + 1
        ElseIf c = ")" Then
2927             depth = depth - 1
2928             If depth = 0 Then PdfLiteralEnd = i: Exit Function
        End If
2930         i = i + 1
    Loop
End Function

Private Function PdfPlan(ByVal data As String, ByRef cleaned As String, ByRef unsafe As Boolean) As String
    Dim outside As String
    Dim streamSpans As Object, streamAt As Long, skipTo As Long, literalEnd As Long, literalLimit As Long, inRaw As Boolean, keyName As String
    Dim regex As Object, found As Object, item As Object, value As String, kind As String, where As String, notes As String, pos As Long, replacement As String, field As String, node As Object, nodes As Object, packet As Object, packets As Object
2938     cleaned = data
2939     unsafe = False
2940     Set regex = CreateObject("VBScript.RegExp")
2941     regex.Global = True
2942     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
2943     Set streamSpans = regex.Execute(data)
2944     regex.Pattern = "(/([A-Za-z0-9#]+)\s*)?(\(|<([0-9a-fA-F\s]*)>)"
2945     Set found = regex.Execute(data)
2946     skipTo = 0
2947     For Each item In found
2948         If item.FirstIndex < skipTo Then GoTo StringDone
2949         value = CStr(item.SubMatches(2))
2950         pos = item.FirstIndex + Len(item.Value) - Len(value) + 1
2951         If value = "(" Then
            ' A real scanner: nested parentheses and backslash escapes. Inside a raw stream it stops at the stream's end.
2953             literalLimit = Len(data)
2954             inRaw = False
2955             Do While streamAt < streamSpans.Count
2956                 If streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length >= pos Then Exit Do
2957                 streamAt = streamAt + 1
            Loop
2959             If streamAt < streamSpans.Count Then
2960                 If streamSpans.Item(streamAt).FirstIndex < pos Then inRaw = True: literalLimit = streamSpans.Item(streamAt).FirstIndex + streamSpans.Item(streamAt).Length
            End If
2962             literalEnd = PdfLiteralEnd(data, pos, literalLimit)
2963             If literalEnd = 0 Then
2964                 If inRaw Then
2965                     skipTo = literalLimit
2966                     GoTo StringDone
                End If
2968                 If Len(notes) > 0 Then notes = notes & "; "
2969                 notes = notes & "elsewhere held an unknown name kind"
2970                 unsafe = True
2971                 Exit For
            End If
2973             value = Mid$(data, pos, literalEnd - pos + 1)
2974             skipTo = literalEnd
        End If
2976         kind = PdfKind(PdfDecoded(value))
2977         If Len(kind) > 0 Then
2978             keyName = PdfNameDecoded(CStr(item.SubMatches(1)))
2979             where = "/" & keyName
2980             If InStr("|Author|Title|Creator|Producer|Subject|Keywords|", "|" & keyName & "|") = 0 Or Len(keyName) = 0 Then where = "elsewhere": unsafe = True
2981             If InStrRev(Left$(data, item.FirstIndex), "<<") <= InStrRev(Left$(data, item.FirstIndex), ">>") Then where = "elsewhere": unsafe = True
2982             If PdfInStream(data, pos) Then where = "inside a content stream": unsafe = True
2983             If Len(notes) > 0 Then notes = notes & "; "
2984             notes = notes & where & " held " & kind
2985             If where <> "inside a content stream" And where <> "elsewhere" Then
2986                 replacement = "(" & String$(Len(value) - 2, "x") & ")"
2987                 If Left$(value, 1) = "<" Then replacement = "<" & String$(Len(value) - 2, "0") & ">"
2988                 Mid$(cleaned, pos, Len(value)) = replacement
            End If
        End If
StringDone:
    Next item
2993     regex.Pattern = "<(x:xmpmeta|xmpmeta)\b[\s\S]*?</(x:xmpmeta|xmpmeta)>"
2994     Set packets = regex.Execute(data)
2995     For Each packet In packets
2996         regex.Pattern = "<[^>]*>|[^<]+"
2997         Set nodes = regex.Execute(packet.Value)
2998         field = "elsewhere"
2999         For Each node In nodes
3000             value = node.Value
3001             If Left$(value, 1) = "<" Then
3002                 For Each item In Array("dc:creator", "xmp:CreatorTool", "pdf:Producer", "dc:title", "dc:description", "pdf:Keywords")
3003                     If Left$(value, Len(CStr(item)) + 1) = "<" & CStr(item) Then field = CStr(item)
3004                     If Left$(value, Len(CStr(item)) + 2) = "</" & CStr(item) Then field = "elsewhere"
                Next item
            Else
3007                 kind = PdfKind(value)
3008                 If Len(kind) > 0 Then
3009                     pos = packet.FirstIndex + node.FirstIndex + 1
3010                     where = field
3011                     If PdfInStream(data, pos) Then where = "inside a content stream"
3012                     If Len(notes) > 0 Then notes = notes & "; "
3013                     notes = notes & where & " held " & kind
3014                     If where = "elsewhere" Or where = "inside a content stream" Then
3015                         unsafe = True
                    Else
3017                         Mid$(cleaned, pos, Len(value)) = String$(Len(value), "x")
                    End If
                End If
            End If
        Next node
    Next packet
3023     outside = cleaned
3024     regex.Pattern = "\bstream[\r\n][\s\S]*?(endstream\b|$)"
3025     For Each item In regex.Execute(cleaned)
3026         kind = PdfKind(item.Value)
3027         If Len(kind) > 0 Then
3028             If Len(notes) > 0 Then notes = notes & "; "
3029             notes = notes & "inside a content stream held " & kind
3030             unsafe = True
        End If
3032         Mid$(outside, item.FirstIndex + 1, Len(item.Value)) = String$(Len(item.Value), ChrW(0))
    Next item
3034     kind = PdfKind(outside)
3035     If Len(kind) > 0 Then
3036         If Len(notes) > 0 Then notes = notes & "; "
3037         notes = notes & "elsewhere held " & kind
3038         unsafe = True
    End If
3040     PdfPlan = notes
End Function

Private Sub PdfWrite(ByVal path As String, ByVal data As String)
    Dim stream As Object
3045     Set stream = CreateObject("ADODB.Stream")
3046     stream.Type = 2
3047     stream.Charset = "iso-8859-1"
3048     stream.Open
3049     stream.WriteText data
3050     stream.SaveToFile path, 2
3051     stream.Close
End Sub

Private Function PdfStreams(ByVal path As String, ByVal data As String) As String
    Dim fs As Object, tempDir As String, scanFile As String, scriptPath As String, script As String, command As String
    Dim code As Long, decoded As String, cleaned As String, notes As String, kind As String, unsafe As Boolean, where As String, label As Variant, scanPass As Long, scanPath As String
    Dim failureNumber As Long, failureText As String
3058     On Error GoTo Failed
3059     Set fs = CreateObject("Scripting.FileSystemObject")
3060     tempDir = fs.BuildPath(fs.GetSpecialFolder(2), "FixtureScan-" & fs.GetTempName)
3061     If Len(currentFolder) > 0 Then
3062         If LCase$(Left$(fs.GetAbsolutePathName(tempDir), Len(fs.GetAbsolutePathName(currentFolder)) + 1)) = LCase$(fs.GetAbsolutePathName(currentFolder) & "\") Then Err.Raise 5, , "scan temp must be outside the output folder"
    End If
3064     fs.CreateFolder tempDir
3065     scanTempDir = tempDir
3066     scanFile = fs.BuildPath(tempDir, "FixtureScan-decoded.bin")
3067     scriptPath = fs.BuildPath(tempDir, "scan.ps1")
3068     script = script & "param([string]$pdf,[string]$output)" & vbCrLf
3069     script = script & "$ErrorActionPreference='Stop'" & vbCrLf
3070     script = script & "try {" & vbCrLf
3071     script = script & " $bytes=[IO.File]::ReadAllBytes($pdf); $enc=[Text.Encoding]::GetEncoding(28591); $text=$enc.GetString($bytes)" & vbCrLf
3072     script = script & " $sink=New-Object IO.MemoryStream; $metadataSink=New-Object IO.MemoryStream" & vbCrLf
3073     script = script & " foreach($m in [regex]::Matches($text,'\bstream(?:\r\n|\r|\n)')) {" & vbCrLf
3074     script = script & "  $prefix=$text.Substring(0,$m.Index).TrimEnd(); if(!$prefix.EndsWith('>>')) { throw 'dictionary' }" & vbCrLf
3075     script = script & "  $depth=1; $i=$prefix.Length-2" & vbCrLf
3076     script = script & "  while($i -gt 0 -and $depth -gt 0) { $i--; $pair=$prefix.Substring([Math]::Max(0,$i-1),2); if($pair -eq '>>'){$depth++;$i--} elseif($pair -eq '<<'){$depth--;$i--} }" & vbCrLf
3077     script = script & "  if($depth -ne 0){throw 'dictionary'}; $dict=$prefix.Substring($i)" & vbCrLf
3078     script = script & "  $dict=[regex]::Replace($dict,'/[^\x00\t\n\f\r ()<>\[\]{}/%]*',{param($m) [regex]::Replace($m.Value,'#([0-9A-Fa-f]{2})',{param($h) [string][char][Convert]::ToInt32($h.Groups[1].Value,16)})})" & vbCrLf
3079     script = script & "  if([regex]::IsMatch($dict,'/[^\x00\t\n\f\r ()<>\[\]{}/%]*#')){throw 'name'}" & vbCrLf
3080     script = script & "  $len=[regex]::Match($dict,'/Length\s+(\d+)\b(?!\s+\d+\s+R)'); if(!$len.Success){throw 'length'}" & vbCrLf
3081     script = script & "  $start=$m.Index+$m.Length; $size=[int]$len.Groups[1].Value; $end=$text.IndexOf('endstream',$start)" & vbCrLf
3082     script = script & "  if($end -lt ($start+$size)){throw 'length'}; if($text.Substring($start+$size,$end-$start-$size) -notmatch '^(\r\n|\r|\n)?$'){throw 'length'}" & vbCrLf
3083     script = script & "  if($dict -notmatch '/Filter\b'){continue}" & vbCrLf
3084     script = script & "  if($dict -notmatch '/Filter\s*/FlateDecode\b'){throw 'filter'}" & vbCrLf
3085     script = script & "  $pred=[regex]::Match($dict,'/Predictor\s+(\d+)'); if($pred.Success -and [int]$pred.Groups[1].Value -ge 2){throw 'predictor'}" & vbCrLf
3086     script = script & "  if($size -lt 8){throw 'inflate'}" & vbCrLf
3087     script = script & "  $cmf=[int]$bytes[$start]; $flg=[int]$bytes[$start+1]" & vbCrLf
3088     script = script & "  if(($cmf -band 15) -ne 8 -or ($cmf -shr 4) -gt 7 -or (($cmf*256+$flg)%31) -ne 0 -or ($flg -band 32) -ne 0){throw 'zlib'}" & vbCrLf
3089     script = script & "  $input=New-Object IO.MemoryStream(,$bytes[($start+2)..($start+$size-5)])" & vbCrLf
3090     script = script & "  $deflate=New-Object IO.Compression.DeflateStream($input,[IO.Compression.CompressionMode]::Decompress)" & vbCrLf
3091     script = script & "  $decoded=New-Object IO.MemoryStream; $buffer=New-Object byte[] 8192" & vbCrLf
3092     script = script & "  try { while(($n=$deflate.Read($buffer,0,$buffer.Length)) -gt 0){$decoded.Write($buffer,0,$n); if($decoded.Length -gt 4194304){throw 'size'}} } finally {$deflate.Dispose();$input.Dispose()}" & vbCrLf
3093     script = script & "  $raw=$decoded.ToArray(); $decoded.Dispose()" & vbCrLf
3094     script = script & "  [long]$a=1; [long]$b=0; foreach($v in $raw){$a=($a+$v)%65521;$b=($b+$a)%65521}" & vbCrLf
3095     script = script & "  [long]$check=($b*65536+$a); [long]$expected=0; for($j=$start+$size-4;$j -lt $start+$size;$j++){$expected=$expected*256+$bytes[$j]}" & vbCrLf
3096     script = script & "  if($check -ne $expected){throw 'checksum'}" & vbCrLf
3097     script = script & "  $destination=$sink; if($dict -match '/Type\s*/Metadata\b'){$destination=$metadataSink}; $destination.Write($raw,0,$raw.Length); $destination.WriteByte(10); if(($sink.Length+$metadataSink.Length) -gt 4194304){throw 'size'}" & vbCrLf
3098     script = script & " }" & vbCrLf
3099     script = script & " [IO.File]::WriteAllBytes($output,$sink.ToArray()); $sink.Dispose(); [IO.File]::WriteAllBytes($output+'.metadata',$metadataSink.ToArray()); $metadataSink.Dispose()" & vbCrLf
3100     script = script & " [IO.File]::WriteAllText($output+'.status','ok'); exit 0" & vbCrLf
3101     script = script & "} catch { [IO.File]::WriteAllText($output+'.status','held:unreadable'); exit 1 }" & vbCrLf
3102     WriteUtf8 scriptPath, script
    ' Outer PowerShell waits for the hidden helper, checks its exit code, and kills it after 60 s.
3104     command = "$p=Start-Process powershell.exe -WindowStyle Hidden -PassThru -ArgumentList '-NoProfile -NonInteractive -ExecutionPolicy Bypass -File """ & Replace(scriptPath, "'", "''") & """ -pdf """ & Replace(path, "'", "''") & """ -output """ & Replace(scanFile, "'", "''") & """'; if(!$p.WaitForExit(60000)){$p.Kill();exit 1};exit $p.ExitCode"
3105     WriteUtf8 fs.BuildPath(tempDir, "launch.ps1"), command
3106     code = CreateObject("WScript.Shell").Run("powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File " & Chr$(34) & fs.BuildPath(tempDir, "launch.ps1") & Chr$(34), 0, True)
3107     If code <> 0 Then GoTo Held
3108     If Not fs.FileExists(scanFile & ".status") Then GoTo Held
3109     If Trim$(ReadLatin1(scanFile & ".status", 256)) <> "ok" Then GoTo Held
3110     For scanPass = 0 To 1
3111         scanPath = scanFile
3112         where = "inside a content stream"
3113         If scanPass = 1 Then
3114             scanPath = scanFile & ".metadata"
3115             where = "in compressed metadata"
        End If
3117         decoded = ReadLatin1(scanPath, 4194304)
3118         notes = PdfPlan(decoded, cleaned, unsafe)
3119         kind = PdfKind(decoded)
3120         If Len(notes) > 0 Or Len(kind) > 0 Then
3121             If Len(kind) = 0 Then
3122                 For Each label In Array("user name", "profile folder", "computer name", "domain", "logon server")
3123                     If InStr(notes, CStr(label)) > 0 Then kind = kind & IIf(Len(kind) > 0, " / ", "") & CStr(label)
                Next label
3125                 If Len(kind) = 0 Then kind = "an unknown name kind"
            End If
3127             PdfStreams = where & " held " & kind
3128             Exit For
        End If
    Next scanPass
ScanCleanup:
3132     On Error Resume Next
3133     Set fs = CreateObject("Scripting.FileSystemObject")
3134     If Len(tempDir) > 0 Then
3135         ScanTempRemove tempDir
    End If
3137     If Err.Number <> 0 Then
3138         PdfStreams = "a compressed part it could not read held an unknown name kind"
3139         Err.Clear
    Else
3141         scanTempDir = ""
    End If
3143     On Error GoTo 0
3144     If failureNumber <> 0 Then Err.Raise failureNumber, "PdfStreams", failureText
3145     Exit Function
Held:
3147     PdfStreams = "a compressed part it could not read held an unknown name kind"
3148     GoTo ScanCleanup
Failed:
3150     failureNumber = Err.Number: failureText = Err.Description
3151     Resume ScanCleanup
End Function

Private Function PdfGuard(ByVal path As String) As String
    Dim data As String, cleaned As String, again As String, notes As String, remaining As String, unsafe As Boolean
3156     stepLabel = currentIdentity & ": pdf privacy check"
3157     On Error GoTo Failed
3158     data = ReadLatin1(path, 4194304)
3159     notes = PdfStreams(path, data)
3160     If Len(notes) > 0 Then PdfGuard = notes: Exit Function
3161     notes = PdfPlan(data, cleaned, unsafe)
3162     If Len(notes) = 0 Then Exit Function
3163     If unsafe Then PdfGuard = notes: Exit Function
3164     PdfWrite path, cleaned
3165     data = ReadLatin1(path, 4194304)
3166     If data <> cleaned Then PdfGuard = notes & "; write/read verification failed": Exit Function
3167     remaining = PdfStreams(path, data)
3168     If Len(remaining) > 0 Then PdfGuard = remaining: Exit Function
3169     remaining = PdfPlan(data, again, unsafe)
3170     If Len(remaining) > 0 Then PdfGuard = notes & "; re-check found a hit": Exit Function
3171     AppendLog currentFolder, currentIdentity, "pdf privacy check", 0, 0, "privacy: pdf " & notes & "; replaced in place, re-checked clean"
3172     RecordMitigation "pdf-metadata-scrubbed", False, True
3173     Exit Function
Failed:
3175     If Len(notes) = 0 Then notes = "elsewhere held an unknown name kind"
3176     Err.Clear
3177     PdfGuard = notes & "; could not be checked or scrubbed"
End Function

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
3183     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
3185     value = CStr(doc.SummaryInfo(field))
3186     If Err.Number <> 0 Then
3187         Err.Clear
3188         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
3190         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
3192         result = NEUTRAL_VALUE
    Else
3194         result = "set by SolidWorks (redacted)"
    End If
3196     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
3201     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
3207     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
3212     For field = 2 To 5
3213         status = SummaryStatus(field)
3214         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
3220     labels = Array("author", "keywords", "comment", "savedby")
3221     For field = 2 To 5
3222         status = rbStatus(field)
3223         If Len(status) = 0 Then status = "not read"
3224         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
3226     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
3232     If launched Then
3233         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
3235         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
3237         note = "user name notice: shown, answer OK"
    End If
3239     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
3244     Set stream = CreateObject("ADODB.Stream")
3245     stream.Type = 2
3246     stream.Charset = charset
3247     stream.Open
3248     stream.LoadFromFile path
3249     text = stream.ReadText
3250     stream.Close
3251     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
3257     Set stream = CreateObject("ADODB.Stream")
3258     stream.Type = 2
3259     stream.Charset = "utf-8"
3260     stream.Open
3261     stream.WriteText text
3262     stream.Position = 0
3263     stream.Type = 1
3264     stream.Position = 3
3265     again = stream.Read
3266     stream.Close
3267     same = (UBound(again) = UBound(bytes))
3268     If same Then
3269         For i = 0 To UBound(bytes)
3270             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
3273     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
3281     Set stream = CreateObject("ADODB.Stream")
3282     stream.Type = 1
3283     stream.Open
3284     stream.LoadFromFile path
3285     size = stream.Size
3286     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
3287     If size = 0 Then
3288         stream.Close
3289         sweepEncoding = "utf-8"
3290         SweepRead = ""
3291         Exit Function
    End If
3293     bytes = stream.Read
3294     stream.Close
3295     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
3296         sweepEncoding = "utf-16-le-bom"
3297         SweepRead = SweepText(path, "unicode")
3298         Exit Function
    End If
3300     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
3301         sweepEncoding = "utf-16-be-bom"
3302         SweepRead = SweepText(path, "unicodeFFFE")
3303         Exit Function
    End If
3305     If size >= 3 Then
3306         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
3307             sweepEncoding = "utf-8-bom"
3308             SweepRead = SweepText(path, "utf-8")
3309             Exit Function
        End If
    End If
3312     For i = 0 To UBound(bytes)
3313         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
3315     text = SweepText(path, "utf-8")
3316     If SweepReencodes(text, bytes) Then
3317         sweepEncoding = "utf-8"
3318         SweepRead = text
3319         Exit Function
    End If
3321     sweepEncoding = "ansi"
3322     channel = FreeFile
3323     Open path For Binary Access Read As #channel
3324     text = Space$(LOF(channel))
3325     Get #channel, , text
3326     Close #channel
3327     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
3333     Select Case sweepEncoding
        Case "utf-8"
3335             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
3337             Set stream = CreateObject("ADODB.Stream")
3338             stream.Type = 2
3339             If sweepEncoding = "utf-16-le-bom" Then
3340                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
3342                 stream.Charset = "unicodeFFFE"
            Else
3344                 stream.Charset = "utf-8"
            End If
3346             stream.Open
3347             stream.WriteText text
3348             stream.SaveToFile path, 2
3349             stream.Close
        Case Else
3351             Set fs = CreateObject("Scripting.FileSystemObject")
3352             If fs.FileExists(path) Then fs.DeleteFile path, True
3353             channel = FreeFile
3354             Open path For Binary Access Write As #channel
3355             Put #channel, , text
3356             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
3363     Set stream = CreateObject("ADODB.Stream")
3364     stream.Type = 2
3365     stream.Charset = "iso-8859-1"
3366     stream.Open
3367     stream.LoadFromFile path
3368     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
3369     text = stream.ReadText
3370     stream.Close
3371     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
3377     Set stream = CreateObject("ADODB.Stream")
3378     stream.Type = 2
3379     stream.Charset = charset
3380     stream.Open
3381     stream.WriteText text
3382     stream.Position = 0
3383     stream.Type = 1
3384     If charset = "utf-8" Then skip = 3
3385     If charset = "unicode" Then skip = 2
3386     stream.Position = skip
3387     If stream.Size > skip Then
3388         bytes = stream.Read
3389         For i = 0 To UBound(bytes)
3390             result = result & ChrW(bytes(i))
        Next i
    End If
3393     stream.Close
3394     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
3400     ok = True
3401     For i = 1 To Len(text)
3402         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
3404     If ok Then
3405         For i = 1 To Len(text)
3406             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
3409     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
3415     For code = 65 To 90
3416         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
3418     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
3426     unit = 1
3427     If wide Then unit = 2
3428     If Len(needle) > 0 Then
3429         pos = InStr(1, data, needle, vbBinaryCompare)
3430         Do While pos > 0 And Not found
3431             before = ""
3432             after = ""
3433             If pos > unit Then before = Mid$(data, pos - unit, 1)
3434             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
3435             If word Then
3436                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
3438                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
3440             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
3443     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
3451     data = AsciiLower(ReadLatin1(path, 4194304))
3452     words(0) = EnvText("USERNAME")
3453     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
3454     words(2) = EnvText("COMPUTERNAME")
3455     words(3) = EnvText("USERDOMAIN")
3456     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
3457     For k = 0 To 4
3458         word = words(k)
3459         If Len(word) > 0 Then
3460             isWord = NameInsideComponents(LCase$(word))
3461             forms(0) = word
3462             forms(1) = LCase$(word)
3463             forms(2) = UCase$(word)
3464             For f = 0 To 2
3465                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
3466                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
3467                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
3468                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
3470                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
3475     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3480     For attempt = 1 To 3
3481         If Not done Then
3482             On Error Resume Next
3483             Err.Clear
3484             If fs.FileExists(path) Then fs.DeleteFile path, True
3485             done = (Err.Number = 0 And Not fs.FileExists(path))
3486             Err.Clear
3487             On Error GoTo 0
        End If
    Next attempt
3490     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
3495     For attempt = 1 To 3
3496         If Not done Then
3497             On Error Resume Next
3498             Err.Clear
3499             fs.CreateTextFile(path, True).Close
3500             done = (Err.Number = 0)
3501             Err.Clear
3502             On Error GoTo 0
        End If
    Next attempt
3505     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
3509     If Len(notes) > 0 Then notes = notes & " | "
3510     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
3519     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
3520     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
3521     why = "stray file, name found"
3522     On Error Resume Next
3523     hit = StrayHasNeedle(path)
3524     If Err.Number <> 0 Then
3525         hit = True
3526         why = "stray file, unreadable"
3527         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
3529     Err.Clear
3530     On Error GoTo 0
3531     If Not hit Then Exit Sub
3532     If SweepDelete(fs, path) Then
3533         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
3535         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
3537         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3538         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
3546     fileName = fs.GetFileName(path)
3547     ext = LCase$(fs.GetExtensionName(path))
3548     If LCase$(Left$(fileName, 12)) = "fixturescan-" Then
3549         privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
3550         SweepNote notes, "zip refused: scan temp in output folder"
3551         Exit Sub
    End If
3553     If InStr(", " & privateStuck & ", ", ", " & fileName & ", ") > 0 Then Exit Sub
3554     If ext = "pdf" Then
3555         If Not nameHolds Is Nothing Then
3556             If nameHolds.Exists(fileName) Then
3557                 If Not namesAllowed Then privateStuck = privateStuck & IIf(Len(privateStuck) > 0, ", ", "") & fileName
3558                 Exit Sub
            End If
        End If
    End If
3562     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
3563         If Not SweepDelete(fs, path) Then
3564             If SweepTruncate(fs, path) Then
3565                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
3567                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
3570         Exit Sub
    End If
3572     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
3573         SweepStray fs, path, fileName, ext, notes
3574         Exit Sub
    End If
3576     For attempt = 1 To 3
3577         If Not done Then
3578             On Error Resume Next
3579             Err.Clear
3580             text = SweepRead(path)
3581             If Err.Number = 0 Then
3582                 cleaned = PrivacyScrub(text)
3583                 If cleaned <> text Then SweepWrite path, cleaned
            End If
3585             done = (Err.Number = 0)
3586             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
3587             Err.Clear
3588             On Error GoTo 0
        End If
    Next attempt
3591     If done Then Exit Sub
3592     reason = "unreadable"
3593     If capped Then reason = "too large to check (over 4 MB)"
3594     sweepEmptiedCount = sweepEmptiedCount + 1
3595     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
3596     sweepEmptied = sweepEmptied & fileName
3597     If SweepTruncate(fs, path) Then
3598         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
3600         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
3602         sweepListFailed = True        ' neither clean nor gone: no zip (fail closed)
3603         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
3609     sweepListFailed = True
3610     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
3611     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
3616     On Error Resume Next
3617     Err.Clear
3618     Set here = fs.GetFolder(dirPath)
3619     If Err.Number = 0 Then Set children = here.Files
3620     If Err.Number = 0 Then
3621         For Each item In children
3622             list = list & item.Path & vbLf
        Next item
    End If
3625     If Err.Number <> 0 Then SweepListFailure dirPath, notes
3626     entries = Split(list, vbLf)
3627     For i = 0 To UBound(entries)
3628         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
3630     list = ""
3631     If Not here Is Nothing Then Set children = here.SubFolders
3632     If Err.Number = 0 And Not here Is Nothing Then
3633         For Each item In children
3634             list = list & item.Path & vbLf
        Next item
    End If
3637     If Err.Number <> 0 Then SweepListFailure dirPath, notes
3638     entries = Split(list, vbLf)
3639     For i = 0 To UBound(entries)
3640         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
3647     Set fs = CreateObject("Scripting.FileSystemObject")
3648     SweepFolder fs, folder, notes
3649     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
3650     If sweepAnsiSkipped Then
3651         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
3652         sweepAnsiSkipped = False
    End If
3654     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3662     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3664     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3666     doc.SummaryInfo(4) = ""
3667     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
3669     doc.SummaryInfo(5) = NEUTRAL_VALUE
3670     Err.Clear
3671     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
3673     Set manager = doc.Extension.CustomPropertyManager("")
3674     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
3676         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
3678         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
3681     configs = doc.GetConfigurationNames()
3682     If Not IsEmpty(configs) Then
3683         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
3685             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
3686             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
3688                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
3690                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
3698     text = Replace(text, "\", "\\")
3699     text = Replace(text, Chr$(34), "\" & Chr$(34))
3700     text = Replace(text, vbCr, "\r")
3701     text = Replace(text, vbLf, "\n")
3702     text = Replace(text, vbTab, "\t")
3703     For code = 0 To 31
3704         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
3706     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
3711     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
3712     Set regex = CreateObject("VBScript.RegExp")
3713     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
3717     text = PrivacyScrub(text)
3718     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
3719     text = regex.Replace(text, "<path>")
3720     regex.Pattern = "\\\\[^\s""']+"
3721     text = regex.Replace(text, "<path>")
3722     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
3723     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
3728     Set stream = CreateObject("ADODB.Stream")
3729     stream.Type = 2
3730     stream.Charset = "utf-8"
3731     stream.Open
3732     stream.WriteText text
3733     stream.Position = 0
3734     stream.Type = 1
3735     stream.Position = 3
3736     Set binaryStream = CreateObject("ADODB.Stream")
3737     binaryStream.Type = 1
3738     binaryStream.Open
3739     stream.CopyTo binaryStream
3740     binaryStream.SaveToFile path, 2
3741     binaryStream.Close
3742     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
3748     If Not replayingPicks Then RememberPick entity, appendSelection, mark
3749     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
3751     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
3753     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
3756     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
3758     If TypeOf entity Is SldWorks.SketchSegment Then
3759         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
3761         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
3763         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
3767         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
3768         selected = TryTopologySelect(topology, appendSelection, data)
3769         afterSelect = before
3770         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
3772             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
3773             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
3774             If Select4Grew(appendSelection, before, afterSelect) Then
3775                 RecordMitigation "select4-false-but-selected", True
3776                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
3777                 selected = True
            End If
        End If
3780         If Not selected Then
3781             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
3783             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
3784                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
3786             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
3793     If Not appendSelection Then pickCount = 0
3794     If pickCount < 0 Then Exit Sub
3795     If pickCount > 3 Then
3796         pickCount = -1
3797         Exit Sub
    End If
3799     Set pickEntities(pickCount) = entity
3800     pickAppends(pickCount) = appendSelection
3801     pickMarks(pickCount) = mark
3802     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
3808     If appendSelection Then
3809         Select4Grew = (after = before + 1)
    Else
3811         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
3820     If Not appendSelection Then Exit Function
3821     RecordMitigation "multiselect2-append-count", True
3822     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3823     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3824     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3825     If after <> before + 1 Then Exit Function
3826     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
3827     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
3833     If Not IsArray(matrix) Then Exit Function
3834     first = LBound(matrix)
3835     If UBound(matrix) - first < 12 Then Exit Function
3836     For i = 0 To 12
3837         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
3839     For i = 0 To 2
3840         For j = 0 To 2
3841             dot = 0#
3842             For k = 0 To 2
3843                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
3845             expected = 0#
3846             If i = j Then expected = 1#
3847             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
3850     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
3856     first = LBound(matrix)
3857     scaleFactor = CDbl(matrix(first + 12))
3858     For j = 0 To 2
3859         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
3861     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
3866     For i = LBound(values) To UBound(values)
3867         If i > LBound(values) Then text = text & ","
3868         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
3870     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
3874     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
3884     matrix = view.ModelToViewTransform.ArrayData
3885     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
3886     first = LBound(matrix)
3887     For i = 0 To 5
3888         ones = 0
3889         zeros = 0
3890         For j = 0 To 2
3891             If i < 3 Then
3892                 value = CDbl(matrix(first + 3 * i + j))
            Else
3894                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
3896             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
3897             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
3899         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
3901     For i = 0 To 2
3902         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
3909     first = LBound(matrix)
3910     For j = 0 To 2
3911         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
3913     For i = 0 To 2
3914         For j = 0 To 2
3915             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3918     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
3924     first = LBound(matrix)
3925     For i = 0 To 2
3926         For j = 0 To 2
3927             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3930     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
3934     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3942     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3947     For i = 0 To 2
3948         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3950     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3956     stored = record(key)
3957     If convert = 0 Then
3958         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3960         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
3967     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
3969         Set curve = entity.GetCurve()
3970         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
3972             If curve.IsLine() Then
3973                 Set record = CreateObject("Scripting.Dictionary")
3974                 record("kind") = "line"
3975                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
3977                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
3979                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
3981                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
3984                 parameters = curve.CircleParams
3985                 Set record = CreateObject("Scripting.Dictionary")
3986                 record("kind") = "circle"
3987                 Set record("entity") = entity
3988                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
3990                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
3991                 record("radius") = CDbl(parameters(6))
3992                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
3994                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function ShiftPoint(ByVal point As Variant, ByVal shift As Variant) As Variant
4001     ShiftPoint = Array(CDbl(point(0)) + CDbl(shift(0)), CDbl(point(1)) + CDbl(shift(1)), CDbl(point(2)) + CDbl(shift(2)))
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal shift As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once moved by `shift`?
    Dim record As Object
4007     For Each record In mine
4008         If Not InsideBox(ShiftPoint(record("p0"), shift), box(1), box(2)) Then Exit Function
4009         If record("kind") = "line" Then
4010             If Not InsideBox(ShiftPoint(record("p1"), shift), box(1), box(2)) Then Exit Function
        End If
    Next record
4013     ComponentFits = True
End Function

Private Function AssemblyOwnPrefix(ByVal prefix As String, ByVal own As String) As Boolean
    Dim tail As String, i As Long
4018     If Len(own) = 0 Then Exit Function
4019     If StrComp(prefix, own, vbTextCompare) = 0 Then AssemblyOwnPrefix = True: Exit Function
4020     If StrComp(Left$(prefix, Len(own) + 1), own & "-", vbTextCompare) <> 0 Then Exit Function
4021     tail = Mid$(prefix, Len(own) + 2)
4022     If Len(tail) = 0 Then Exit Function
4023     For i = 1 To Len(tail)
4024         If Mid$(tail, i, 1) < "0" Or Mid$(tail, i, 1) > "9" Then Exit Function
    Next i
4026     AssemblyOwnPrefix = True
End Function

Private Sub AddAssemblyEdges(ByVal view As Object, ByVal components As Variant, ByVal found As Collection, ByVal assemblyName As String)
    ' The drawing view of an assembly (D19a): IView.GetVisibleEntities2 takes the component whose edges are wanted (Nothing gives a part's), so each component
    ' the view shows is asked in turn (IView.GetVisibleComponents). components(k) = Array(name, low, high, shift) in meters: the component's box in the assembly
    ' and where its own origin stands there. The reported points are taken as assembly coordinates when they all lie in that box, else as the part's own
    ' coordinates moved by the shift (mitigation drawing-assembly-edges-part-space); when neither fits, the recipe fails naming the component.
    Dim shown As Variant, component As Variant, label As String, k As Long, which As Long, raw As Variant, mine As Collection, record As Object
    Dim shift As Variant, seen As String, viewName As String, moved As Boolean, box As Variant, size As Long, shownNames As String, shownCount As Long
    stepLabel = currentIdentity & ": AddAssemblyEdges GetName2"
4037     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
4039     shown = view.GetVisibleComponents()
4040     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
4042     For Each component In shown
4043         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
4045         shownNames = shownNames & CStr(component.Name2)
4046         shownCount = shownCount + 1
    Next component
4048     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
4049     seen = ","
4050     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
4052         label = CStr(component.Name2)
4053         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
        ' Only a prefix that is exactly the assembly's own name is removed: a component under any other prefix (sub-1/pin-1) is not top-level and never matches.
4055         If InStr(label, "/") > 0 Then
4056             If AssemblyOwnPrefix(Left$(label, InStr(label, "/") - 1), assemblyName) And InStr(InStr(label, "/") + 1, label, "/") = 0 Then label = Mid$(label, InStr(label, "/") + 1)
        End If
4058         size = Len(label)
4059         Do While size > 0
4060             If Mid$(label, size, 1) Like "#" Then
4061                 size = size - 1
            Else
4063                 Exit Do
            End If
        Loop
4066         If size > 0 And size < Len(label) Then
4067             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
4069         which = -1
4070         For k = 0 To UBound(components)
4071             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
4073         If which >= 0 Then
4074             box = components(which)
4075             label = CStr(components(which)(0))
4076             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
4078             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
4079             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
4080             Set mine = New Collection
4081             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
4083             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
4084             shift = Array(0#, 0#, 0#)
4085             moved = False
4086             If Not ComponentFits(mine, box, shift) Then
4087                 shift = box(3)
4088                 moved = True
4089                 If Not ComponentFits(mine, box, shift) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
4091             If moved Then
4092                 RecordMitigation "drawing-assembly-edges-part-space", True, True
4093                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
4095             For Each record In mine
4096                 record("p0") = ShiftPoint(record("p0"), shift)
4097                 If record("kind") = "line" Then record("p1") = ShiftPoint(record("p1"), shift)
4098                 If record("kind") = "circle" Then record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(record("raw")(3)), CDbl(record("raw")(4)), CDbl(record("raw")(5)), CDbl(record("raw")(6)))
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
4100                 found.Add record
            Next record
        End If
    Next component
4104     For k = 0 To UBound(components)
4105         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String, Optional ByVal components As Variant, Optional ByVal assemblyName As String) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails. An assembly's view is read component by component (AddAssemblyEdges).
    Dim matrix As Variant, raw As Variant, found As Collection, record As Object
    Dim convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
4116     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
4118     matrix = view.ModelToViewTransform.ArrayData
4119     drop = ViewDrop(view)
4120     Set found = New Collection
4121     If IsArray(components) Then
4122         AddAssemblyEdges view, components, found, assemblyName
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
4125         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
4126         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
4127         AddEdgeRecords found, raw
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
4130     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
4131     chosen = -1
4132     For convert = 0 To 1
4133         ok = True
4134         For Each record In found
4135             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
4136             If record("kind") = "line" Then
4137                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
4140         If ok Then
4141             chosen = convert
4142             Exit For
        End If
    Next convert
4145     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
4146     spaceName = IIf(chosen = 0, "model", "view")
4147     For Each record In found
4148         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
4149         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
4150         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
4153             axis = record("axis")
4154             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
4156             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
4157             If Abs(size - 1#) > 0.000001 Then
4158                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
4160                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
4162                 record("faceOn") = 0
            Else
4164                 record("faceOn") = -1
            End If
4166             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
4169     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
4175     For Each record In records
4176         If record("kind") = "line" Then
4177             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
4178                 Set PlanSingle = record
4179                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
4188     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
4190     For Each key In record.Keys
4191         If IsObject(record(key)) Then
4192             Set copy(key) = record(key)
        Else
4194             copy(key) = record(key)
        End If
    Next key
4197     copy("rung") = rung
4198     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
4204     For Each record In records
4205         If record("kind") = "circle" Then
4206             If record("faceOn") = 1 Then
4207                 centre = record("a")
4208                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
4210                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
4211                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
4221     For Each record In records
4222         If record("kind") = "line" Then
4223             a = record("a")
4224             b = record("b")
4225             runX = b(0) - a(0)
4226             runY = b(1) - a(1)
4227             size = Sqr(runX * runX + runY * runY)
4228             If size > 0.000000001 Then
4229                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
4230                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
4231                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
4232                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
4233                         Set PlanLine = record
4234                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
4245     For Each record In records
4246         If record("kind") = "circle" Then
4247             If NearFlat(record("a"), point) Then
4248                 Set PlanReference = record
4249                 Exit Function
            End If
        End If
    Next record
4253     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
4260     For Each record In records
4261         If record("kind") = "circle" Then
4262             If record("faceOn") = 0 Then
4263                 centre = record("a")
4264                 axisFlat = record("flatAxis")
4265                 runX = point(0) - centre(0)
4266                 runY = point(1) - centre(1)
4267                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
4269                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
4270                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
4281     dx = second(0) - first(0)
4282     dy = second(1) - first(1)
4283     length = Sqr(dx * dx + dy * dy)
4284     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
4285     Set lineRecord = PlanSingle(records, first, second)
4286     If Not lineRecord Is Nothing Then
4287         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4289         DimensionPlan.Add lineRecord
4290         Exit Function
    End If
4292     Set one = PlanReference(records, first, dx / length, dy / length)
4293     Set two = PlanReference(records, second, dx / length, dy / length)
4294     If Not one Is Nothing And Not two Is Nothing Then
4295         If Not one Is two Then
4296             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4298             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4300             DimensionPlan.Add two
4301             Exit Function
        End If
    End If
4304     Set lineRecord = PlanDiameter(records, first, second, length)
4305     If Not lineRecord Is Nothing Then
4306         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4308         DimensionPlan.Add lineRecord
4309         Exit Function
    End If
4311     Set one = PlanRim(records, first, dx / length, dy / length)
4312     Set two = PlanRim(records, second, dx / length, dy / length)
4313     If one Is Nothing And two Is Nothing Then Exit Function
4314     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
4315     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
4316     If one Is Nothing Or two Is Nothing Then Exit Function
4317     If one("entity") Is two("entity") Then Exit Function
4318     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
4320     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
4322     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
4326     On Error GoTo Failed
4327     Pick entity, appendSelection, 0
4328     TryPick = True
4329     Exit Function
Failed:
4331     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
4337     For Each record In plan
4338         If Len(kinds) > 0 Then kinds = kinds & "+"
4339         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
4342     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
4344     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4346     doc.ClearSelection2 True
4347     Set pickView = view
4348     i = 0
4349     For Each record In plan
4350         If Not TryPick(record("entity"), i > 0) Then
4351             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
4353             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
4354             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
4356         i = i + 1
    Next record
4358     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
4360     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
4362     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
4364     Set display = doc.AddDimension2(textX, textY, 0#)
4365     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
4367     Set dimensionValue = display.GetDimension2(0)
4368     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
4370     measured = dimensionValue.SystemValue / 0.001
4371     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
4373     doc.ClearSelection2 True
4374     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
4380     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
4382     Set view = drawingInterface.GetFirstView()
4383     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
4385         Set display = view.GetFirstDisplayDimension5()
4386         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
4388             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
4389             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
4391             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
4393             If seen.Exists(key) Then
4394                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
4397                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
4400             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
4403         Set view = view.GetNextView()
    Loop
4405     For i = LBound(expected) To UBound(expected)
4406         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
4408         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
4409         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
4411             seen.Remove key
        Else
4413             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
4417     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
4418     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
4425     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
4427     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
4428     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
4430     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
4431     If Err.Number = 0 Then SaveFile path
4432     failureNumber = Err.Number
4433     failure = Err.Description
4434     failingStep = stepLabel
4435     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
4437     app.SetUserPreferenceIntegerValue swDxfVersion, previous
4438     stepLabel = failingStep
4439     On Error GoTo 0
4440     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
4441     stepLabel = currentIdentity & ": DXF file check"
4442     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
4444     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
4446     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
4448     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
