Attribute VB_Name = "FixtureDrawings"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main. Optional second macro: it draws the parts an earlier Fixture Builder run left in a folder.
' Fixture Drawings version 2026.11.27.3 (the drawings package). It opens the parts read-only and never writes into that folder.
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
' Fixture Builder version 2026.11.27.3 (sheet metal, expect.json checks, round 5).
Private Const BUILDER_VERSION As String = "2026.11.27.3"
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
Private privateCount As Long
Private privateKeptNames As String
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
    Dim noticeNote As String, sweepNotes As String, zipError As String, swept As Boolean, descendNote As String, personalNote As String
118     On Error GoTo Fatal
119     currentIdentity = "setup"
    ' First of all, before SolidWorks is touched or a folder made: the output root (the builder's, in Public\Documents unless the settings say
    ' otherwise) must carry no personal path; the run folder is checked next, then the drawing template.
122     target = PackageOutputRoot()
123     finalMessage = PersonalPathReason(target)
124     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main SldWorks"
126     Set app = Application.SldWorks
127     Set fs = CreateObject("Scripting.FileSystemObject")
128     runFolder = PackageNewestRun(target)
129     If Not IsUnattended() Then
130         runFolder = InputBox("Folder of an earlier Fixture Builder run (the one that holds the .sldprt files; it must be in a neutral folder, as the builder 2026.11.25.3 or later makes). The drawings go into a new folder in the builder's output folder; nothing in the run folder is changed.", "Dutchman Fixtures", runFolder)
    End If
132     runFolder = Trim$(runFolder)
133     Do While Len(runFolder) > 3 And Right$(runFolder, 1) = "\"
134         runFolder = Left$(runFolder, Len(runFolder) - 1)
    Loop
136     If Len(runFolder) = 0 Then
137         If Not IsUnattended() Then MsgBox "No folder was chosen, so nothing was drawn.", vbInformation, "SolidWorks fixtures"
138         Exit Sub
    End If
    ' Only a folder that is not a full path with a drive letter is refused here; a personal one is asked about below, once the folder to draw from is known.
141     finalMessage = PackageRunFolderReason(runFolder)
142     If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = currentIdentity & ": main FolderExists"
144     If Not fs.FolderExists(runFolder) Then
145         finalMessage = "That folder was not found, so nothing was drawn: " & runFolder
146         GoTo Cleanup
    End If
    ' A zip extracted inside a folder of its own name leaves the parts one folder down: use that folder, and check it exactly as the chosen one.
149     runFolder = PackageDescend(runFolder, descendNote)
150     If Len(descendNote) > 0 Then
151         finalMessage = PackageRunFolderReason(runFolder)
152         If Len(finalMessage) > 0 Then GoTo Cleanup
    End If
    ' A part keeps its own save path and a drawing keeps the part's: a run in a personal folder puts that path into every drawing. One OK/Cancel box
    ' says which rule fired; OK draws (the output stays in the neutral root and private), Cancel draws nothing.
156     finalMessage = PackageRunFolderNotice(runFolder, personalNote)
157     If Len(finalMessage) > 0 Then GoTo Cleanup
158     finalMessage = PackageTemplateRefusal()
159     If Len(finalMessage) > 0 Then GoTo Cleanup
    ' The up-front notice, once per run: Cancel draws nothing.
161     noticeNote = NoticeStep(False)
162     If Len(noticeNote) = 0 Then
163         finalMessage = "Canceled at the user name notice. Nothing was drawn."
164         GoTo Cleanup
    End If
166     For i = 2 To 5
167         rbStatus(i) = ""
    Next i
169     sweepEmptied = ""
170     privateRun = (InStr(personalNote, "drawing anyway on OK") > 0)
171     privateKept = False
172     privateCount = 0
173     privateKeptNames = ""
174     sweepEmptiedCount = 0
175     sweepListFailed = False
176     sweepAnsiSkipped = False
177     packageFolder = runFolder
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
179     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
180     inputSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
182     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
184     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
185     rebuildSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
187     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": main GetUserPreferenceToggle"
189     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
190     warnSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
192     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": main GetUserPreferenceIntegerValue"
194     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
195     actionSaved = True
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
197     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": main RevisionNumber"
199     revision = app.RevisionNumber()
200     pieces = Split(revision, ".")
201     swMajor = CLng(pieces(0))
202     version = CStr(CLng(pieces(0)) + 1992)
203     build = "0"
204     If UBound(pieces) > 0 Then
205         build = pieces(1)
206         For i = 2 To UBound(pieces)
207             build = build & "-" & pieces(i)
        Next i
    End If
    ' Always a NEW folder in the output root: FixtureDrawings-SolidWorks-<version>, then -2, -3 ... Never deleted or reused.
211     EnsureFolder fs, target
212     outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION
    stepLabel = currentIdentity & ": main BuildPath"
214     folder = fs.BuildPath(target, outName)
215     attempt = 1
    stepLabel = currentIdentity & ": main FolderExists"
217     Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
218         attempt = attempt + 1
219         outName = "FixtureDrawings-SolidWorks-" & BUILDER_VERSION & "-" & CStr(attempt)
    stepLabel = currentIdentity & ": main BuildPath"
221         folder = fs.BuildPath(target, outName)
    Loop
    stepLabel = currentIdentity & ": main CreateFolder" & " " & apiInputs & " " & callInputs
224     fs.CreateFolder folder
225     resultRows = ""
    stepLabel = currentIdentity & ": main BuildPath"
227     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
    stepLabel = currentIdentity & ": main GetFileName"
229     AppendLog folder, "setup", "Fixture Drawings " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision & "; run folder " & fs.GetFileName(runFolder) & "; output folder " & outName & "; personal-path check: passed (" & PackageCheckScope(personalNote) & ")"
230     AppendLog folder, "setup", "template path", 0, 0, "template path: neutral"
231     If Len(descendNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, descendNote
232     If Len(personalNote) > 0 Then AppendLog folder, "setup", "option", 0, 0, personalNote
233     AppendLog folder, "setup", "user name notice", 0, 0, noticeNote
234     For i = 0 To PackageCount() - 1
235         RunPackage i, folder, version, build, CLng(pieces(0))
    Next i
    ' Once per run: what the folder holds (counts and file names only), so a wrong folder shows.
238     If CountStatus("skipped") > 0 Then AppendLog folder, "setup", "option", 0, 0, PackageHoldsText(runFolder)
239     AppendLog folder, "setup", "summary", 0, 0, "summary: ok=" & CStr(CountStatus("ok")) & " failed=" & CStr(CountStatus("failed")) & _
        " not_scripted=" & CStr(CountStatus("not_scripted")) & " skipped=" & CStr(CountStatus("skipped"))
241     AppendLog folder, "setup", "summary info", 0, 0, ReadbackText()
242     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks stamps the saving user in each file: not removable by the API"
243     AppendLog folder, "setup", "summary info", 0, 0, "SolidWorks also records its Windows temp folder (under your user profile) in each native file; we keep native files private and publish only STEP and files we've checked clean."
    ' Before the zip: every file in the output folder, listed or not, is scrubbed (see PrivacySweep).
245     swept = True
246     sweepNotes = PrivacySweep(folder)
247     If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
248     zipMade = False
249     If Not sweepListFailed Then zipMade = MakeZip(folder)        ' a folder that could not be checked is never zipped
250     zipError = folder & "-zip-error.txt"
    stepLabel = currentIdentity & ": main FileExists"
252     If fs.FileExists(zipError) Then SweepFile fs, zipError, sweepNotes
253     If zipMade Then SaveSetting "DutchmanFixtures", "SolidWorksBuilder", "LastZip", folder & ".zip"
254     finishText = FinishMessage(CountStatus("ok") + CountStatus("failed") + CountStatus("not_scripted") + CountStatus("skipped"), _
        CountStatus("ok"), CountStatus("failed"), CountStatus("not_scripted"), CountStatus("skipped"), folder & ".zip", zipMade, folder)
256     AppendLog folder, "setup", "finish", 0, 0, finishText
257     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
260     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
261     On Error Resume Next
262     swept = False        ' an error after the sweep (in the zip step) is swept again on the way out
263     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
264     Resume Cleanup
Cleanup:
266     On Error Resume Next
267     Err.Clear
    ' Every way out of main passes here: the folder is swept once, so an error part way leaves no unswept text file.
269     If Len(folder) > 0 And Not swept Then
270         swept = True
271         sweepNotes = PrivacySweep(folder)
272         If Len(sweepNotes) > 0 Then AppendLog folder, "setup", "privacy sweep", 0, 0, sweepNotes
    End If
274     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceIntegerValue"
276     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
277     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
278     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
280     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
281     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
282     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
284     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
285     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
286     Err.Clear
    stepLabel = currentIdentity & ": main SetUserPreferenceToggle"
288     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
289     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
290     Err.Clear
    ' FIXTURE_UNATTENDED=1: no Explorer window and no message box, only the log line written above.
292     If Len(finalMessage) > 0 Then
293         If Not IsUnattended() Then MsgBox PrivacyScrub(finalMessage), vbExclamation, "SolidWorks fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
295         If zipMade Then
    stepLabel = currentIdentity & ": main Run"
297             CreateObject("WScript.Shell").Run "explorer.exe /select,""" & folder & ".zip""", 1, False
        Else
    stepLabel = currentIdentity & ": main Run"
300             CreateObject("WScript.Shell").Run "explorer.exe """ & folder & """", 1, False
        End If
302         Err.Clear
303         MsgBox PrivacyScrub(finishText), vbInformation, "SolidWorks fixtures"
    End If
End Sub

Private Function PackageOutputRoot() As String
    ' The builder's output root: OUTPUT_FOLDER when it is set, else the launcher's OutputRoot setting, else the neutral default
    ' (Public\Documents\FixtureBuilder). The old Documents\FixtureBuilder is never looked in: it is a personal folder.
    Dim rootFolder As String
311     rootFolder = OUTPUT_FOLDER
312     If Len(rootFolder) = 0 Then rootFolder = GetSetting("DutchmanFixtures", "SolidWorksBuilder", "OutputRoot", "")
313     If Len(rootFolder) = 0 Then rootFolder = DefaultOutputRoot()
314     PackageOutputRoot = rootFolder
End Function

Private Function PackageRunFolderReason(ByVal runFolder As String) As String
    ' "" unless the run folder is not a full path starting with a drive letter, which is refused. A personal run folder is asked about instead
    ' (PackageRunFolderNotice). The text never repeats the folder.
320     If Not DriveRooted(runFolder) Then
321         PackageRunFolderReason = "The run folder was refused because the folder must be a full path starting with a drive letter. Nothing was drawn."
    End If
End Function

Private Function PackageRunFolderNotice(ByVal runFolder As String, ByRef note As String) As String
    ' "" to go on, else the message that nothing was drawn. note is the option line for the log ("" when the run folder is not personal): the rule
    ' PersonalWhy gives, never the path. One OK/Cancel box; an unattended run is not asked and draws nothing.
    Dim why As String
329     note = ""
330     why = PersonalWhy(runFolder, True)
331     If Len(why) = 0 Then Exit Function
332     If IsUnattended() Then
333         note = "run folder: personal (" & why & "); cancelled (unattended run, not asked)"
    ElseIf MsgBox("The run folder looks personal: " & why & ". Drawings store their part's full path, so these drawings would carry it. If you press OK they are drawn and kept private (not published). Press Cancel to draw nothing.", vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
335         note = "run folder: personal (" & why & "); drawing anyway on OK"
336         Exit Function
    Else
338         note = "run folder: personal (" & why & "); cancelled"
    End If
340     PackageRunFolderNotice = "Canceled at the run folder notice (" & note & "). Nothing was drawn."
End Function

Private Function PackageCheckScope(ByVal personalNote As String) As String
    ' What the setup line says was checked and passed.
345     PackageCheckScope = "output folder and run folder"
346     If Len(personalNote) > 0 Then PackageCheckScope = "output folder; the run folder is personal, see its option line"
End Function

Private Function PackageHeldCount(ByVal folderPath As String) As Long
    ' How many of the model files the drawings need are in the folder (FileExists ignores case).
    Dim fs As Object, i As Long
352     Set fs = CreateObject("Scripting.FileSystemObject")
353     For i = 0 To PackageCount() - 1
    stepLabel = currentIdentity & ": PackageHeldCount FileExists"
355         If fs.FileExists(folderPath & "\" & PackageModel(i) & PackageExtension(i)) Then PackageHeldCount = PackageHeldCount + 1
    Next i
End Function

Private Function PackageDescend(ByVal runFolder As String, ByRef note As String) As String
    ' A zip extracted inside a folder of its own name leaves the parts one folder down. When the chosen folder holds none of the model files and exactly
    ' one folder named like it (or FixtureBuilder-SolidWorks-*) that holds some, that folder is used. One level only; a folder that holds parts is never
    ' descended from. The note names folders by name only.
    Dim fs As Object, child As Object, found As Object, matches As Long, ownName As String
364     note = ""
365     PackageDescend = runFolder
366     If PackageHeldCount(runFolder) > 0 Then Exit Function
367     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageDescend GetFileName"
369     ownName = fs.GetFileName(runFolder)
    stepLabel = currentIdentity & ": PackageDescend GetFolder"
371     For Each child In fs.GetFolder(runFolder).SubFolders
    stepLabel = currentIdentity & ": PackageDescend Name"
373         If StrComp(child.Name, ownName, vbTextCompare) = 0 Or InStr(1, child.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
374             matches = matches + 1
375             Set found = child
        End If
    Next child
378     If matches <> 1 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Path"
380     If PackageHeldCount(found.Path) = 0 Then Exit Function
    stepLabel = currentIdentity & ": PackageDescend Name"
382     If StrComp(found.Name, ownName, vbTextCompare) = 0 Then
383         note = "run folder: " & ownName & " holds no part files but one folder of the same name that does (a zip extracted inside a folder of its own name); drawing from that folder"
    Else
    stepLabel = currentIdentity & ": PackageDescend Name"
386         note = "run folder: " & ownName & " holds no part files but one folder, " & found.Name & ", that does (a zip extracted inside another folder); drawing from that folder"
    End If
    stepLabel = currentIdentity & ": PackageDescend Path"
389     PackageDescend = found.Path
End Function

Private Function PackageHoldsText(ByVal folderPath As String) As String
    ' What the run folder holds, in counts and model file names only (never a path), for a run with a skipped drawing.
    Dim fs As Object, held As String, wanted As String, heldCount As Long, i As Long, fileName As String
    Dim folderCount As Long, otherCount As Long, shown As String, folderNoun As String, fileNoun As String
396     Set fs = CreateObject("Scripting.FileSystemObject")
397     For i = 0 To PackageCount() - 1
398         fileName = PackageModel(i) & PackageExtension(i)
    stepLabel = currentIdentity & ": PackageHoldsText FileExists"
400         If fs.FileExists(folderPath & "\" & fileName) Then
401             heldCount = heldCount + 1
402             If Len(held) > 0 Then held = held & ", "
403             held = held & fileName
        End If
405         If i < 2 Then wanted = wanted & fileName & ", "
    Next i
407     shown = held
408     If heldCount = 0 Then shown = wanted & "..."
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
410     folderCount = fs.GetFolder(folderPath).SubFolders.Count
    stepLabel = currentIdentity & ": PackageHoldsText GetFolder"
412     otherCount = fs.GetFolder(folderPath).Files.Count - heldCount
413     folderNoun = " folders"
414     If folderCount = 1 Then folderNoun = " folder"
415     fileNoun = " other files"
416     If otherCount = 1 Then fileNoun = " other file"
417     PackageHoldsText = "run folder holds " & CStr(heldCount) & " of the " & CStr(PackageCount()) & " model files (" & shown & "); it holds " & CStr(folderCount) & folderNoun & " and " & CStr(otherCount) & fileNoun
End Function

Private Function PackageTemplateRefusal() As String
    ' The drawing template is the only one the package uses (a drawing keeps the path of its template and sheet format).
    Dim path As String
423     On Error Resume Next
424     path = ResolveTemplate("drawing")
425     Err.Clear
426     On Error GoTo 0
427     If Len(path) > 0 Then PackageTemplateRefusal = PersonalTemplateReason("drawing", path)
End Function

Private Function PackageNewestRun(ByVal rootFolder As String) As String
    ' The newest FixtureBuilder-SolidWorks-* folder under the (neutral) output root ("" when there is none).
    Dim fs As Object, candidate As Object, best As Object
433     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageNewestRun FolderExists"
435     If Not fs.FolderExists(rootFolder) Then Exit Function
    stepLabel = currentIdentity & ": PackageNewestRun GetFolder"
437     For Each candidate In fs.GetFolder(rootFolder).SubFolders
    stepLabel = currentIdentity & ": PackageNewestRun Name"
439         If InStr(1, candidate.Name, "FixtureBuilder-SolidWorks-", vbTextCompare) = 1 Then
440             If best Is Nothing Then
441                 Set best = candidate
            ElseIf candidate.DateLastModified > best.DateLastModified Then
443                 Set best = candidate
            End If
        End If
    Next candidate
    stepLabel = currentIdentity & ": PackageNewestRun Path"
448     If Not best Is Nothing Then PackageNewestRun = best.Path
End Function

Private Function FinishMessage(ByVal total As Long, ByVal made As Long, ByVal failed As Long, ByVal notScripted As Long, ByVal skipped As Long, ByVal zipPath As String, ByVal zipMade As Boolean, ByVal folder As String) As String
    Dim noun As String, counts As String
453     noun = "drawings"
454     If total = 1 Then noun = "drawing"
455     counts = CStr(total) & " " & noun & ": " & CStr(made) & " made, " & CStr(failed) & " failed, " & CStr(notScripted) & _
        " not scripted, " & CStr(skipped) & " skipped (details in FixtureDrawings.log)." & EmptiedLine()
457     If privateCount > 0 Then
458         counts = counts & vbLf & CStr(privateCount) & IIf(privateCount = 1, " drawing is", " drawings are") & " private: the run folder is a personal folder, so the drawings carry its personal path, as you agreed; keep them private (they are not published)."
    End If
460     counts = counts & vbLf & "The drawings package reads the builder run folder, so keep that folder."
461     If sweepListFailed Then
462         FinishMessage = counts & vbLf & "The zip was not made because the output folder could not be checked; nothing was sent."
    ElseIf zipMade Then
464         FinishMessage = counts & vbLf & "Next: post this zip in your builder thread, or send it to Dutchy in a Discord direct message:" & vbLf & zipPath
    Else
466         FinishMessage = counts & vbLf & "The zip could not be made (the reason is in FixtureDrawings.log and " & folder & "-zip-error.txt)." & vbLf & _
            "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and post that zip in your builder thread or send it to Dutchy in a Discord direct message:" & vbLf & folder
    End If
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
473     channel = FreeFile
474     Open folder & "\FixtureDrawings.log" For Append As #channel
475     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
478     Close #channel
End Sub

Private Sub RunPackage(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    ' One companion drawing entry: skipped (not made by the builder, or its part file is not in the folder), not scripted, drawn, or failed with
    ' the step and the call inputs. A failure never stops the next entry.
    Dim identity As String, status As String, message As String, files As String, started As Double, elapsed As Double
    Dim fs As Object, title As Variant, removeFailed As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
487     On Error GoTo Failed
488     Set doc = Nothing
489     Set loadedDocs = Nothing
490     privateKept = False
491     attemptErrorsSaved = False
492     started = Timer
493     identity = PackageId(index)
494     currentIdentity = identity
495     currentFolder = folder
496     Set mitigations = CreateObject("Scripting.Dictionary")
497     Set primaryFailures = CreateObject("Scripting.Dictionary")
498     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
499     apiInputs = "": callInputs = ""
500     stepLabel = identity & ": preflight"
501     status = "failed"
502     files = "[]"
503     Set fs = CreateObject("Scripting.FileSystemObject")
504     Select Case PackageState(index)
        Case 1
506             status = "not_scripted"
507             message = PackageReason(index)
        Case Else
509             If major < 26 Then
510                 status = "not_scripted"
511                 message = "needs SolidWorks 2018+"
            ElseIf Not fs.FileExists(packageFolder & "\" & PackageModel(index) & PackageExtension(index)) Then
513                 status = "skipped"
514                 message = "the part file is not in this folder"
            Else
516                 AttemptPackage index, folder
517                 status = "ok"
518                 If privateKept Then
519                     privateCount = privateCount + 1
520                     AppendLog folder, identity, "option", 0, 0, "kept private: carries the run folder's personal path, as agreed"
                End If
522                 files = "[" & Quote(identity & ".slddrw") & "," & Quote(identity & ".pdf") & "," & Quote(identity & ".dxf") & "]"
            End If
    End Select
525     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
528     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
529     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
530     status = "failed"
531     files = "[]"
532     Resume Finished
Finished:
534     On Error GoTo CleanupFailed
535     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": RunPackage ShowFeatureErrorDialog"
537         If attemptErrorsSaved Then doc.ShowFeatureErrorDialog = attemptOldErrors
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
539         app.CloseDoc doc.GetTitle()
    End If
541     Set doc = Nothing
542     If Not loadedDocs Is Nothing Then
543         For Each title In loadedDocs
    stepLabel = currentIdentity & ": RunPackage CloseDoc"
545             app.CloseDoc CStr(title)
        Next title
    End If
548     Set loadedDocs = Nothing
    ' The drawing is closed first, so its files are not locked; a removal that fails is added after the error that led here, never in its place.
550     If status <> "ok" Then
551         removeFailed = PackageRemoveFiles(folder, identity)
552         If Len(removeFailed) > 0 Then
553             AppendLog folder, currentIdentity, "removing the files", 0, 0, removeFailed
554             If Len(message) > 0 Then message = message & "; then "
555             message = message & "removing the files failed: " & removeFailed
556             files = "[]"
        End If
    End If
559     On Error GoTo ReportFailed
560     elapsed = Timer - started
561     If elapsed < 0 Then elapsed = elapsed + 86400#
562     PackageRow identity, status, message, files, version, build, elapsed
563     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
564     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
567     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
568     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
569     status = "failed"
570     files = "[]"
571     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
574     Err.Raise Err.Number, "RunPackage reporting", Err.Description
End Sub

Private Sub PackageRow(ByVal identity As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal version As String, ByVal build As String, ByVal elapsed As Double)
    Dim resultRow As String, priorRows As String
579     priorRows = resultRows
580     If Len(priorRows) > 0 Then priorRows = priorRows & ","
581     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & IIf(privateKept And status = "ok", ",""private"":true", "") & "}"
585     resultRows = priorRows & resultRow
586     WriteUtf8 currentFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function PackageRemoveFiles(ByVal folder As String, ByVal identity As String) As String
    ' A drawing that did not finish leaves no half-made file behind. "" when all are gone, else what failed: the reason and the file name (never a path).
    Dim fs As Object, extension As Variant, path As String
592     Set fs = CreateObject("Scripting.FileSystemObject")
593     For Each extension In Array(".slddrw", ".pdf", ".dxf")
    stepLabel = currentIdentity & ": PackageRemoveFiles BuildPath"
595         path = fs.BuildPath(folder, identity & CStr(extension))
    stepLabel = currentIdentity & ": PackageRemoveFiles FileExists"
597         If fs.FileExists(path) Then
598             On Error Resume Next
599             Err.Clear
    stepLabel = currentIdentity & ": PackageRemoveFiles DeleteFile"
601             fs.DeleteFile path
602             If Err.Number <> 0 Then
603                 If Len(PackageRemoveFiles) > 0 Then PackageRemoveFiles = PackageRemoveFiles & ", "
604                 PackageRemoveFiles = PackageRemoveFiles & Err.Description & " (" & identity & CStr(extension) & ")"
605                 Err.Clear
            End If
607             On Error GoTo 0
        End If
    Next extension
End Function

Private Sub AttemptPackage(ByVal index As Long, ByVal folder As String)
    ' One drawing in its own new document: the part opened read-only and silent first (so the new drawing is the active document afterwards, and the
    ' part is closed unsaved), the plan, the read-backs, the privacy blanking, the title block text, then the three files.
    Dim identity As String, fs As Object, template As String, model As Object, modelErrors As Long, modelWarnings As Long
    Dim native As String, pdfFile As String, dxfFile As String
617     identity = currentIdentity
618     Set loadedDocs = New Collection
619     Set fs = CreateObject("Scripting.FileSystemObject")
620     template = ResolveTemplate("drawing")
621     stepLabel = identity & ": model open"
    stepLabel = currentIdentity & ": AttemptPackage OpenDoc6"
623     Set model = app.OpenDoc6(packageFolder & "\" & PackageModel(index) & PackageExtension(index), PackageDocType(index), swOpenDocOptions_Silent + swOpenDocOptions_ReadOnly, "", modelErrors, modelWarnings)
624     If modelErrors <> 0 Then Err.Raise 5, , "SolidWorks OpenDoc6 error " & CStr(modelErrors) & " opening the drawing model"
625     Require model, "The drawing model could not be opened"
626     Set packageModelDoc = model
    stepLabel = currentIdentity & ": AttemptPackage Add"
628     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": AttemptPackage NewDocument"
630     Set doc = app.NewDocument(template, 0, 0#, 0#)
631     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": AttemptPackage GetFileName"
633     AppendLog folder, currentIdentity, "option", 0, 0, "drawing template: " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
635     attemptOldErrors = doc.ShowFeatureErrorDialog
636     attemptErrorsSaved = True
    stepLabel = currentIdentity & ": AttemptPackage ShowFeatureErrorDialog"
638     doc.ShowFeatureErrorDialog = False
639     BuildPackage index
640     PackageFinish
641     BlankProperties
642     BuildPackageTitle index
643     native = identity & ".slddrw"
644     pdfFile = identity & ".pdf"
645     dxfFile = identity & ".dxf"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
647     SaveFile fs.BuildPath(folder, native)
648     stepLabel = identity & ": pdf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
650     SaveFile fs.BuildPath(folder, pdfFile)
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
652     PackageFileCheck fs.BuildPath(folder, pdfFile), "PDF"
653     stepLabel = identity & ": dxf export"
    stepLabel = currentIdentity & ": AttemptPackage BuildPath"
655     ExportDrawing fs.BuildPath(folder, dxfFile)
End Sub

Private Sub PackageFileCheck(ByVal path As String, ByVal kind As String)
    Dim fs As Object
660     stepLabel = currentIdentity & ": " & kind & " file check"
661     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": PackageFileCheck FileExists"
663     If Not fs.FileExists(path) Then Err.Raise 5, , "The " & kind & " export wrote no file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFile"
665     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The " & kind & " export wrote an empty file"
    stepLabel = currentIdentity & ": PackageFileCheck GetFileName"
667     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & kind & ": " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes"
End Sub

Private Sub PackageStart(ByVal partFile As String, ByVal lowMm As Variant, ByVal highMm As Variant)
671     packagePart = packageFolder & "\" & partFile
672     packageComponents = Empty
673     packageLow = Array(CDbl(lowMm(0)) * 0.001, CDbl(lowMm(1)) * 0.001, CDbl(lowMm(2)) * 0.001)
674     packageHigh = Array(CDbl(highMm(0)) * 0.001, CDbl(highMm(1)) * 0.001, CDbl(highMm(2)) * 0.001)
675     Set packageViews = CreateObject("Scripting.Dictionary")
676     Set packageRecords = CreateObject("Scripting.Dictionary")
677     Set packageDrops = CreateObject("Scripting.Dictionary")
678     Set packageSpaces = CreateObject("Scripting.Dictionary")
679     Set packageTitle = CreateObject("Scripting.Dictionary")
680     packageOrder = ""
681     packageDimCount = 0
682     packageRatioN = 1#
683     packageRatioD = 1#
684     packageSheetW = 0.297
685     packageSheetH = 0.21
686     packageScalePending = False
End Sub

Private Sub PackageAssembly(ByVal components As Variant)
    ' An assembly's components: Array(name, low, high, shift) in meters (their boxes in the assembly and where each one's origin stands), for the edges.
691     packageComponents = components
End Sub

Private Function PackageBomTemplate() As String
    ' The BOM table template: bom-standard.sldbomtbt, exactly, from the install's template folder (lang\<language>\). No other file is taken instead and the empty
    ' path (SolidWorks's own default) is not asked for: a template in a personal folder could put a path in the file, so one that is absent or personal fails
    ' the drawing precisely. Only the file name is ever logged.
    Dim fs As Object, install As String, candidate As String, found As Boolean
699     Set fs = CreateObject("Scripting.FileSystemObject")
700     On Error Resume Next
    stepLabel = currentIdentity & ": PackageBomTemplate GetExecutablePath"
702     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": PackageBomTemplate GetExtensionName"
704     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": PackageBomTemplate BuildPath"
706     candidate = fs.BuildPath(fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage()), BOM_TEMPLATE)
    stepLabel = currentIdentity & ": PackageBomTemplate FileExists"
708     found = fs.FileExists(candidate)
709     If Err.Number <> 0 Then
710         found = False
711         Err.Clear
    End If
713     On Error GoTo 0
714     If found Then
715         If Len(PersonalTemplateReason("BOM table", candidate)) > 0 Then
716             AppendLog currentFolder, currentIdentity, "option", 0, 0, "parts list: the install's BOM template " & BOM_TEMPLATE & " is in a personal folder and is not used"
717             found = False
        End If
    End If
720     If Not found Then Err.Raise 5, , "no usable BOM template (" & BOM_TEMPLATE & ") outside personal folders"
721     PackageBomTemplate = candidate
End Function

Private Sub PackagePartsList(ByVal anchor As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal rows As Variant)
    ' The parts list: the base view is selected and IView.InsertBomTable4 inserts a top-level BOM table hanging from the recipe's corner of the sheet
    ' (UseAnchorPoint False, so X and Y are the corner); the table is then read back and must be the assembly's components. InsertBomTable4 answers a
    ' BomTableAnnotation; RowCount, ColumnCount and Text belong to ITableAnnotation, so the answer is assigned to a variable of that type (the query).
    Dim fs As Object, baseView As Object, x As Double, y As Double, configuration As String, template As String
    Dim bomResult As Object, tableAnnotation As SldWorks.TableAnnotation
730     Set fs = CreateObject("Scripting.FileSystemObject")
731     Set baseView = packageViews("base")
732     x = fractionX * packageSheetW
733     y = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackagePartsList Name"
735     configuration = CStr(packageModelDoc.ConfigurationManager.ActiveConfiguration.Name)
736     template = PackageBomTemplate()
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
738     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackagePartsList GetName2"
740     callInputs = "parts list in " & baseView.GetName2() & " at(m)=" & NumberList(Array(x, y)) & " anchor " & CStr(anchor) & " top level only, configuration " & configuration & ", template " & fs.GetFileName(template)
    stepLabel = currentIdentity & ": PackagePartsList SelectByID2" & " " & apiInputs & " " & callInputs
742     If Not doc.Extension.SelectByID2(baseView.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected for the parts list: " & callInputs
    stepLabel = currentIdentity & ": PackagePartsList InsertBomTable4"
744     Set bomResult = baseView.InsertBomTable4(False, x, y, anchor, swBomType_TopLevelOnly, configuration, template, False, swNumberingType_Detailed, False)
    stepLabel = currentIdentity & ": PackagePartsList ClearSelection2"
746     doc.ClearSelection2 True
747     Require bomResult, "IView.InsertBomTable4 returned no table: " & callInputs
748     Set tableAnnotation = bomResult
749     Require tableAnnotation, "The parts list table does not answer ITableAnnotation: " & callInputs
750     PackagePartsListCheck tableAnnotation, rows
End Sub

Private Function PackageWholeNumber(ByVal text As String) As Boolean
    ' Only digits: "1" is a quantity, "1.5", "1,0", "-1" and "" are not.
    Dim i As Long
756     If Len(text) = 0 Or Len(text) > 9 Then Exit Function
757     For i = 1 To Len(text)
758         If Not Mid$(text, i, 1) Like "#" Then Exit Function
    Next i
760     PackageWholeNumber = True
End Function

Private Function PackagePartName(ByVal text As String) As String
    ' A parts list's part number cell as a part name: without any <...> part, lower case, without .sldprt or .sldasm.
    Dim opens As Long, closes As Long
766     text = Trim$(text)
767     opens = InStr(text, "<")
768     Do While opens > 0
769         closes = InStr(opens, text, ">")
770         If closes = 0 Then Exit Do
771         text = Left$(text, opens - 1) & Mid$(text, closes + 1)
772         opens = InStr(text, "<")
    Loop
774     text = LCase$(Trim$(text))
775     If Right$(text, 7) = ".sldprt" Or Right$(text, 7) = ".sldasm" Then text = Left$(text, Len(text) - 7)
776     PackagePartName = text
End Function

Private Sub PackagePartsListCheck(ByVal tableAnnotation As SldWorks.TableAnnotation, ByVal rows As Variant)
    ' The table's rows (ITableAnnotation RowCount, ColumnCount, Text) against the assembly: its header row has PART NUMBER and QTY. columns, and each
    ' other row is one component and its quantity: every (part name, quantity) of the recipe's assembly, and nothing else.
    Dim rowCount As Long, columnCount As Long, r As Long, c As Long, header As Long, nameColumn As Long, quantityColumn As Long, cell As String
    Dim count As Long, i As Long, k As Long, names() As String, quantities() As Long, used() As Boolean, matched As Boolean, quantityText As String
    Dim got As String, headerText As String
    stepLabel = currentIdentity & ": PackagePartsListCheck RowCount"
786     rowCount = CLng(tableAnnotation.RowCount)
    stepLabel = currentIdentity & ": PackagePartsListCheck ColumnCount"
788     columnCount = CLng(tableAnnotation.ColumnCount)
789     header = -1
790     nameColumn = -1
791     quantityColumn = -1
792     For r = 0 To rowCount - 1
793         For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
795             cell = UCase$(Trim$(CStr(tableAnnotation.Text(r, c))))
796             If header < 0 And (cell = "QTY" Or cell = "QTY.") Then
797                 header = r
798                 quantityColumn = c
            End If
        Next c
    Next r
802     If header < 0 Then Err.Raise 5, , "The parts list has no header row with a QTY. column in its " & CStr(rowCount) & " rows and " & CStr(columnCount) & " columns"
803     For c = 0 To columnCount - 1
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
805         cell = UCase$(Trim$(CStr(tableAnnotation.Text(header, c))))
806         If Len(headerText) > 0 Then headerText = headerText & " | "
807         headerText = headerText & cell
808         If nameColumn < 0 And Replace(cell, " ", "") = "PARTNUMBER" Then nameColumn = c
    Next c
810     If nameColumn < 0 Then Err.Raise 5, , "The parts list has no PART NUMBER column (its header reads " & headerText & ")"
811     count = rowCount - 1
812     If count <> UBound(rows) + 1 Then Err.Raise 5, , "The parts list has " & CStr(count) & " rows, the assembly has " & CStr(UBound(rows) + 1) & " components"
813     ReDim names(count - 1)
814     ReDim quantities(count - 1)
815     ReDim used(count - 1)
816     i = 0
817     For r = 0 To rowCount - 1
818         If r <> header Then
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
820             names(i) = PackagePartName(CStr(tableAnnotation.Text(r, nameColumn)))
    stepLabel = currentIdentity & ": PackagePartsListCheck Text"
822             quantityText = Trim$(CStr(tableAnnotation.Text(r, quantityColumn)))
823             If Not PackageWholeNumber(quantityText) Then Err.Raise 5, , "The parts list quantity " & quantityText & " of " & names(i) & " is not a whole number"
824             quantities(i) = CLng(quantityText)
825             If Len(got) > 0 Then got = got & ", "
826             got = got & names(i) & " " & CStr(quantities(i))
827             i = i + 1
        End If
    Next r
830     For k = 0 To UBound(rows)
831         matched = False
832         For i = 0 To count - 1
833             If Not used(i) And names(i) = LCase$(CStr(rows(k)(0))) And quantities(i) = CLng(rows(k)(1)) Then
834                 used(i) = True
835                 matched = True
836                 Exit For
            End If
        Next i
839         If Not matched Then Err.Raise 5, , "The parts list has no row for " & CStr(rows(k)(0)) & " with the quantity " & CStr(rows(k)(1)) & " (it reads: " & got & ")"
    Next k
841     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing parts list: " & CStr(count) & " rows read back, " & got
End Sub

Private Function PackageSheetProperties(ByVal sheetObject As Object) As Variant
    ' ISheet.GetProperties2 as exactly eight values (paper size, template, scale numerator and denominator, first angle, width, height,
    ' same custom property), or Empty when SolidWorks does not give them.
    Dim values As Variant, first As Long, same As Variant
848     On Error Resume Next
    stepLabel = currentIdentity & ": PackageSheetProperties GetProperties2"
850     values = sheetObject.GetProperties2()
851     If Err.Number <> 0 Then
852         Err.Clear
853         Exit Function
    End If
855     On Error GoTo 0
856     If Not IsArray(values) Then Exit Function
857     first = LBound(values)
858     If UBound(values) - first < 6 Then Exit Function
859     same = False
860     If UBound(values) - first >= 7 Then same = values(first + 7)
861     PackageSheetProperties = Array(values(first), values(first + 1), values(first + 2), values(first + 3), values(first + 4), values(first + 5), values(first + 6), same)
End Function

Private Sub PackageSetting(ByVal what As String, ByVal preference As Long, ByVal wanted As Long)
    ' A document preference the drawing must have (the standard, the units): read from the template's drawing, set when it differs, read again.
    Dim found As Long, again As Long, mitigation As String
867     callInputs = "preference=" & CStr(preference) & " wanted=" & CStr(wanted)
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
869     found = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
870     If found = wanted Then Exit Sub
871     mitigation = "drawing-" & what & "-set"
872     RecordMitigation mitigation, True, True
    stepLabel = currentIdentity & ": PackageSetting SetUserPreferenceInteger"
874     If Not doc.Extension.SetUserPreferenceInteger(preference, swDetailingNoOptionSpecified, wanted) Then Err.Raise 5, , "The drawing " & what & " could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageSetting GetUserPreferenceInteger"
876     again = doc.Extension.GetUserPreferenceInteger(preference, swDetailingNoOptionSpecified)
877     If again <> wanted Then Err.Raise 5, , "The drawing " & what & " stays " & CStr(again) & ", not " & CStr(wanted) & ", after setting it: " & callInputs
878     fallbackSuccesses(mitigation) = fallbackSuccesses(mitigation) + 1
879     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing " & what & ": the template had " & CStr(found) & ", set to " & CStr(wanted)
End Sub

Private Sub PackageSheet(ByVal standard As Long, ByVal units As Long, ByVal paper As Long, ByVal paperWidth As Double, ByVal paperHeight As Double, ByVal numerator As Double, ByVal denominator As Double)
    Dim sheetObject As Object, properties As Variant, text As String
884     Set drawingInterface = DrawingDocument(doc)
    stepLabel = currentIdentity & ": PackageSheet GetCurrentSheet"
886     Set sheetObject = drawingInterface.GetCurrentSheet()
887     Require sheetObject, "The new drawing has no current sheet"
888     Set packageSheetObject = sheetObject
889     If standard >= 0 Then PackageSetting "standard", swDetailingDimensionStandard, standard
890     If units >= 0 Then PackageSetting "units", swUnitsLinear, units
891     properties = PackageSheetProperties(sheetObject)
892     If paper >= 0 Then
893         callInputs = "PaperSz=" & CStr(paper) & " Width=" & NumberList(Array(paperWidth)) & " Height=" & NumberList(Array(paperHeight))
894         If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties: " & callInputs
895         If CLng(properties(0)) <> paper Then
896             RecordMitigation "drawing-sheet-size-set", True, True
            ' ISheet.SetProperties2 returns nothing (interop 32.1.0, void): it is read back, not checked for a result.
    stepLabel = currentIdentity & ": PackageSheet SetProperties2"
899             sheetObject.SetProperties2 paper, CLng(properties(1)), CDbl(properties(2)), CDbl(properties(3)), CBool(properties(4)), paperWidth, paperHeight, CBool(properties(7))
900             properties = PackageSheetProperties(sheetObject)
901             If IsEmpty(properties) Then Err.Raise 5, , "ISheet.GetProperties2 returned no sheet properties after setting the size: " & callInputs
902             If CLng(properties(0)) <> paper Then Err.Raise 5, , "The sheet size stays " & CStr(CLng(properties(0))) & ", not " & CStr(paper) & ", after setting it: " & callInputs
903             fallbackSuccesses("drawing-sheet-size-set") = fallbackSuccesses("drawing-sheet-size-set") + 1
        End If
    End If
906     If Not IsEmpty(properties) Then
907         packageSheetW = CDbl(properties(5))
908         packageSheetH = CDbl(properties(6))
    End If
910     callInputs = "Numerator=" & NumberList(Array(numerator)) & " Denominator=" & NumberList(Array(denominator))
    stepLabel = currentIdentity & ": PackageSheet SetScale"
912     If Not sheetObject.SetScale(numerator, denominator, False, False) Then Err.Raise 5, , "ISheet.SetScale failed: " & callInputs
913     packageRatioN = numerator
914     packageRatioD = denominator
915     properties = PackageSheetProperties(sheetObject)
916     If IsEmpty(properties) Then
        ' The scale cannot be read from the sheet: every view's own scale is checked instead (and counted once the first one is right).
918         RecordMitigation "drawing-sheet-scale-from-views", True, True
919         packageScalePending = True
920         text = "unknown"
    Else
922         If Abs(CDbl(properties(2)) * denominator - CDbl(properties(3)) * numerator) > 0.000000001 Then Err.Raise 5, , "The sheet scale reads back " & NumberList(Array(properties(2), properties(3))) & ", not " & NumberList(Array(numerator, denominator)) & ": " & callInputs
923         text = CStr(CBool(properties(4)))
    End If
925     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: sheet " & NumberList(Array(packageSheetW, packageSheetH)) & " m, scale " & NumberList(Array(numerator, denominator)) & ", first angle " & text
End Sub

Private Sub PackageCheckScale(ByVal view As Object, ByVal what As String, ByVal ownN As Double, ByVal ownD As Double)
    ' The view is at the sheet's scale, or at (ownN : ownD), a scale the recipe gives that view alone (ownD = 0 means none): set on the view and read back.
    Dim wanted As Double
931     wanted = packageRatioN / packageRatioD
932     If ownD > 0 Then wanted = ownN / ownD
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
934     If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then
        ' The sheet scale was set first; a view that still is not at it is given the scale itself.
936         If ownD = 0 Then RecordMitigation "drawing-view-scale-explicit", True, True
    stepLabel = currentIdentity & ": PackageCheckScale UseSheetScale"
938         view.UseSheetScale = 0
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
940         view.ScaleDecimal = wanted
    stepLabel = currentIdentity & ": PackageCheckScale ScaleDecimal"
942         If Abs(view.ScaleDecimal - wanted) > 0.000000001 Then Err.Raise 5, , "The " & what & " view scale is " & NumberList(Array(view.ScaleDecimal)) & ", not " & NumberList(Array(wanted)) & ", after setting it: " & callInputs
943         If ownD = 0 Then
944             fallbackSuccesses("drawing-view-scale-explicit") = fallbackSuccesses("drawing-view-scale-explicit") + 1
        Else
946             AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & what & " view has its own scale " & NumberList(Array(ownN, ownD)) & ", set on the view and read back"
        End If
    End If
949     If packageScalePending Then
950         packageScalePending = False
951         fallbackSuccesses("drawing-sheet-scale-from-views") = fallbackSuccesses("drawing-sheet-scale-from-views") + 1
    End If
End Sub

Private Function PackageModelView(ByVal orientation As String, ByVal what As String, ByVal x As Double, ByVal y As Double, ByVal ownN As Double, ByVal ownD As Double) As Object
    Dim created As Object
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
958     doc.ClearSelection2 True
959     callInputs = "model=" & Mid$(packagePart, InStrRev(packagePart, "\") + 1) & " view=" & orientation & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageModelView CreateDrawViewFromModelView3" & " " & apiInputs & " " & callInputs
961     Set created = drawingInterface.CreateDrawViewFromModelView3(packagePart, orientation, x, y, 0#)
962     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageModelView ClearSelection2"
964     doc.ClearSelection2 True
965     PackageCheckScale created, what, ownN, ownD
966     Set PackageModelView = created
End Function

Private Function PackageProjectedView(ByVal what As String, ByVal x As Double, ByVal y As Double) As Object
    Dim created As Object, source As Object
971     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
973     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageProjectedView GetName2"
975     callInputs = "projected from " & source.GetName2() & " at(m)=" & NumberList(Array(x, y)) & ",0"
    stepLabel = currentIdentity & ": PackageProjectedView SelectByID2" & " " & apiInputs & " " & callInputs
977     If Not doc.Extension.SelectByID2(source.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The base view could not be selected to project from: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView CreateUnfoldedViewAt3" & " " & apiInputs & " " & callInputs
979     Set created = drawingInterface.CreateUnfoldedViewAt3(x, y, 0#, False)
980     Require created, "The " & what & " view was not created: " & callInputs
    stepLabel = currentIdentity & ": PackageProjectedView ClearSelection2"
982     doc.ClearSelection2 True
983     PackageCheckScale created, what, 0#, 0#
984     Set PackageProjectedView = created
End Function

Private Function PackageViewAxis(ByVal view As Object) As Long
    ' The model axis a view looks along, or -1 when it looks along none (a tilted view).
989     On Error Resume Next
990     PackageViewAxis = ViewDrop(view)
991     If Err.Number <> 0 Then
992         PackageViewAxis = -1
993         Err.Clear
    End If
End Function

Private Function PackageAxisText(ByVal axisIndex As Long) As String
998     If axisIndex >= 0 And axisIndex < 3 Then PackageAxisText = Mid$("XYZ", axisIndex + 1, 1) Else PackageAxisText = "no model axis"
End Function

Private Sub PackageDeleteView(ByVal view As Object)
    stepLabel = currentIdentity & ": PackageDeleteView GetName2"
1003     callInputs = "delete " & view.GetName2()
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1005     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageDeleteView SelectByID2" & " " & apiInputs & " " & callInputs
1007     If Not doc.Extension.SelectByID2(view.GetName2(), "DRAWINGVIEW", 0#, 0#, 0#, False, 0, Nothing, 0) Then Err.Raise 5, , "The view could not be selected to delete it: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView DeleteSelection2"
1009     If Not doc.Extension.DeleteSelection2(swDelete_Absorbed) Then Err.Raise 5, , "The view could not be deleted: " & callInputs
    stepLabel = currentIdentity & ": PackageDeleteView ClearSelection2"
1011     doc.ClearSelection2 True
End Sub

Private Function PackageViewSign(ByVal view As Object, ByVal axisIndex As Long) As Long
    ' Which side of the model the viewer is on along the axis (+1 or -1): the view's own z axis (toward the viewer) is column 2 of the rotation.
    Dim matrix As Variant
    stepLabel = currentIdentity & ": PackageViewSign ArrayData"
1018     matrix = view.ModelToViewTransform.ArrayData
1019     If CDbl(matrix(LBound(matrix) + 3 * axisIndex + 2)) > 0 Then PackageViewSign = 1 Else PackageViewSign = -1
End Function

Private Function PackageViewOk(ByVal view As Object, ByVal axisIndex As Long, ByVal signValue As Long) As Boolean
1023     If PackageViewAxis(view) <> axisIndex Then Exit Function
1024     If signValue <> 0 Then
1025         If PackageViewSign(view, axisIndex) <> signValue Then Exit Function
    End If
1027     PackageViewOk = True
End Function

Private Sub PackageBase(ByVal orientation As String, ByVal axisIndex As Long, ByVal acrossIndex As Long, ByVal upIndex As Long, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, found As Long, matrix As Variant, rightPart As Double, upPart As Double
1032     Set created = PackageModelView(orientation, "base", fractionX * packageSheetW, fractionY * packageSheetH, 0#, 0#)
1033     found = PackageViewAxis(created)
1034     If found <> axisIndex Then Err.Raise 5, , "The base view " & orientation & " looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & ": " & callInputs
    ' The sign, not only the axis: model +across must point to the right on the sheet and model +up must point up (the recipe's Z-up world).
    stepLabel = currentIdentity & ": PackageBase ArrayData"
1037     matrix = created.ModelToViewTransform.ArrayData
1038     rightPart = CDbl(matrix(LBound(matrix) + 3 * acrossIndex))
1039     upPart = CDbl(matrix(LBound(matrix) + 3 * upIndex + 1))
1040     If rightPart <= 0.5 Or upPart <= 0.5 Then Err.Raise 5, , "The base view " & orientation & " does not show the recipe's orientation: model +" & PackageAxisText(acrossIndex) & " has the x component " & NumberList(Array(rightPart)) & " and model +" & PackageAxisText(upIndex) & " the y component " & NumberList(Array(upPart)) & " on the sheet; they must be right and up: " & callInputs
1041     Set packageViews("base") = created
1042     packageOrder = "base"
    stepLabel = currentIdentity & ": PackageBase GetName2"
1044     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: base view " & created.GetName2() & " " & orientation & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageProjected(ByVal direction As String, ByVal axisIndex As Long, ByVal signValue As Long, ByVal fractionX As Double, ByVal fractionY As Double, ByVal oppositeX As Double, ByVal oppositeY As Double)
    Dim created As Object, found As Long
1049     Set created = PackageProjectedView(direction, fractionX * packageSheetW, fractionY * packageSheetH)
1050     found = PackageViewAxis(created)
1051     If Not PackageViewOk(created, axisIndex, signValue) Then
        ' A first-angle template puts the projected view on the other side: delete it and place it on the opposite side of the base view.
1053         RecordMitigation "drawing-projection-opposite-side", True, True
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1055         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found) & " with the viewer on another side than wanted (" & CStr(signValue) & " along " & PackageAxisText(axisIndex) & "); deleting it and projecting on the opposite side"
1056         PackageDeleteView created
1057         Set created = PackageProjectedView(direction, oppositeX * packageSheetW, oppositeY * packageSheetH)
1058         found = PackageViewAxis(created)
1059         If Not PackageViewOk(created, axisIndex, signValue) Then Err.Raise 5, , "The " & direction & " view looks along " & PackageAxisText(found) & ", not " & PackageAxisText(axisIndex) & " (viewer side " & CStr(signValue) & "), on either side of the base view: " & callInputs
1060         fallbackSuccesses("drawing-projection-opposite-side") = fallbackSuccesses("drawing-projection-opposite-side") + 1
    End If
1062     Set packageViews(direction) = created
1063     packageOrder = packageOrder & "," & direction
    stepLabel = currentIdentity & ": PackageProjected GetName2"
1065     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: " & direction & " view " & created.GetName2() & " looks along " & PackageAxisText(found)
End Sub

Private Sub PackageIso(ByVal numerator As Double, ByVal denominator As Double, ByVal fractionX As Double, ByVal fractionY As Double)
    Dim created As Object, ownN As Double, ownD As Double
1070     If numerator * packageRatioD <> denominator * packageRatioN Then
1071         ownN = numerator
1072         ownD = denominator
    End If
1074     Set created = PackageModelView("*Isometric", "iso", fractionX * packageSheetW, fractionY * packageSheetH, ownN, ownD)
    stepLabel = currentIdentity & ": PackageIso ArrayData"
1076     If Not MatrixUsable(created.ModelToViewTransform.ArrayData) Then Err.Raise 5, , "The isometric view transform is not a rotation: " & callInputs
1077     If PackageViewAxis(created) >= 0 Then Err.Raise 5, , "The isometric view is an axis-aligned view (it looks along " & PackageAxisText(PackageViewAxis(created)) & "): " & callInputs
1078     Set packageViews("iso") = created
    stepLabel = currentIdentity & ": PackageIso GetName2"
1080     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: isometric view " & created.GetName2() & " is not axis-aligned"
End Sub

Private Function PackageTryPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The dimension plan of a view, or Nothing when the two points coincide in that view (a view that looks along the line between them cannot show it).
    Dim failure As String, failureNumber As Long
1086     On Error Resume Next
1087     Set PackageTryPlan = DimensionPlan(records, first, second)
1088     failureNumber = Err.Number
1089     failure = Err.Description
1090     Err.Clear
1091     On Error GoTo 0
1092     If failureNumber <> 0 Then
1093         If InStr(1, failure, "coincide", vbTextCompare) = 0 Then Err.Raise failureNumber, , failure
1094         Set PackageTryPlan = Nothing
    End If
End Function

Private Function PackageRung(ByVal plan As Collection) As String
    ' The mitigation name of a dimension made by a plan form D05a's plan does not make: the plan's records carry it (see dimension_rung in the Python twin).
    Dim k As Long
    stepLabel = currentIdentity & ": PackageRung Count"
1102     For k = 1 To plan.Count
    stepLabel = currentIdentity & ": PackageRung Exists"
1104         If plan(k).Exists("rung") Then
1105             PackageRung = plan(k)("rung")
1106             Exit Function
        End If
    Next k
End Function

Private Function PackageLastDimensionType(ByVal view As Object) As String
    ' swDimensionType_e of the view's last display dimension (IDisplayDimension.GetType), for the log; never a failure on its own.
    Dim display As Object, last As Object, failure As Long
1114     On Error Resume Next
    stepLabel = currentIdentity & ": PackageLastDimensionType GetFirstDisplayDimension5"
1116     Set display = view.GetFirstDisplayDimension5()
1117     Do While Not display Is Nothing
1118         Set last = display
    stepLabel = currentIdentity & ": PackageLastDimensionType GetNext3"
1120         Set display = display.GetNext3()
    Loop
    stepLabel = currentIdentity & ": PackageLastDimensionType GetType"
1123     If Not last Is Nothing Then PackageLastDimensionType = CStr(last.GetType())
1124     failure = Err.Number
1125     Err.Clear
1126     On Error GoTo 0
1127     If failure <> 0 Or last Is Nothing Then PackageLastDimensionType = "unreadable"
End Function

Private Sub PackageDimension(ByVal valueMm As Double, ByVal firstMm As Variant, ByVal secondMm As Variant)
    Dim first As Variant, second As Variant, labels As Variant, k As Long, key As String, plan As Collection, chosen As String
    Dim activeView As Object, outline As Variant, measured As Double, text As String, drop As Long, spaceName As String, index As Long, rung As String, failure As String, failureNumber As Long, found As Long, stopAt As Long
1133     index = packageDimCount
1134     packageDimCount = packageDimCount + 1
1135     If index = 0 Then
1136         ReDim packageValues(0)
    Else
1138         ReDim Preserve packageValues(index)
    End If
1140     packageValues(index) = valueMm
1141     first = Array(CDbl(firstMm(0)) * 0.001, CDbl(firstMm(1)) * 0.001, CDbl(firstMm(2)) * 0.001)
1142     second = Array(CDbl(secondMm(0)) * 0.001, CDbl(secondMm(1)) * 0.001, CDbl(secondMm(2)) * 0.001)
1143     labels = Split(packageOrder, ",")
1144     For k = 0 To UBound(labels)
1145         key = CStr(labels(k))
    stepLabel = currentIdentity & ": PackageDimension Exists"
1147         If Not packageRecords.Exists(key) Then
1148             Set activeView = packageViews(key)
1149             Set packageRecords(key) = DrawingEdges(activeView, packageLow, packageHigh, drop, spaceName, packageComponents)
1150             packageDrops(key) = drop
1151             packageSpaces(key) = spaceName
        End If
1153         Set plan = PackageTryPlan(packageRecords(key), FlatPoint(first, packageDrops(key)), FlatPoint(second, packageDrops(key)))
1154         If Not plan Is Nothing Then
1155             chosen = key
1156             Exit For
        End If
    Next k
1159     If Len(chosen) = 0 Then Err.Raise 5, , "No view shows the edges for the " & NumberList(Array(valueMm)) & " dimension between " & NumberList(firstMm) & " and " & NumberList(secondMm) & " (mm)"
1160     Set activeView = packageViews(chosen)
    stepLabel = currentIdentity & ": PackageDimension GetOutline"
1162     outline = activeView.GetOutline()
1163     rung = PackageRung(plan)
1164     If Len(rung) > 0 Then RecordMitigation rung, True, True
1165     On Error Resume Next
1166     measured = AddDrawingDimension(activeView, plan, IIf(outline(0) > outline(2), outline(0), outline(2)) + PACKAGE_TEXT_STEP * (index + 1), IIf(outline(1) > outline(3), outline(1), outline(3)) + PACKAGE_TEXT_STEP * (index + 1), valueMm, "dimension " & CStr(index + 1))
1167     failureNumber = Err.Number
1168     failure = Err.Description
1169     Err.Clear
1170     On Error GoTo 0
1171     If failureNumber <> 0 Then
1172         found = InStr(1, failure, "measured ", vbTextCompare)
1173         stopAt = 0
1174         If found > 0 Then stopAt = InStr(found, failure, " mm, not", vbTextCompare)
        ' " mm, not" absent (or before the number): a negative length would raise Err 5 here, so the failure goes out as it is.
1176         If rung = "drawing-dimension-edge-on-circles" And found > 0 And stopAt > found + 9 Then
1177             Err.Raise failureNumber, , "edge-on circles: SolidWorks measured " & Mid$(failure, found + 9, stopAt - found - 9) & " mm, not center to center (" & NumberList(Array(valueMm)) & " mm): " & failure
        End If
1179         Err.Raise failureNumber, , failure
    End If
1181     If Len(rung) > 0 Then fallbackSuccesses(rung) = fallbackSuccesses(rung) + 1
1182     If rung = "drawing-dimension-edge-on-circles" Then
        ' What SolidWorks reported, raw, so a first real run shows what happened: each circle's CircleParams (center, axis, radius), how many edges were
        ' selected and the type of the dimension SolidWorks made.
    stepLabel = currentIdentity & ": PackageDimension Count"
1186         For k = 1 To plan.Count
1187             If plan(k)("kind") = "circle" Then text = text & "; circle " & CStr(k) & " CircleParams " & NumberList(plan(k)("raw"))
        Next k
    stepLabel = currentIdentity & ": PackageDimension Count"
1190         AppendLog currentFolder, currentIdentity, "option", 0, 0, "edge-on circles: " & Mid$(text, 3) & "; " & CStr(plan.Count) & " edges selected; dimension type (swDimensionType_e) " & PackageLastDimensionType(activeView)
1191         text = ""
    End If
    stepLabel = currentIdentity & ": PackageDimension Count"
1194     For k = 0 To plan.Count - 1
1195         If k > 0 Then text = text & " + "
1196         text = text & plan(k + 1)("kind")
    Next k
    stepLabel = currentIdentity & ": PackageDimension GetName2"
1199     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing dimension " & NumberList(Array(valueMm)) & ": " & chosen & " view " & activeView.GetName2() & ", " & text & ", entity coordinates were " & packageSpaces(chosen) & " coordinates, measured " & Replace(Format$(measured, "0.000000"), ",", ".") & " mm"
End Sub

Private Function PackageBoxFits(ByVal matrix As Variant, ByVal outline As Variant) As Boolean
    ' Every corner of the model box, mapped through the matrix, lies inside the view's outline (within SECTION_TOLERANCE).
    Dim a As Long, b As Long, c As Long, p As Variant
    Dim leftEdge As Double, rightEdge As Double, bottomEdge As Double, topEdge As Double
1206     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1207     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1208     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1209     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1210     For a = 0 To 1
1211         For b = 0 To 1
1212             For c = 0 To 1
1213                 p = MatrixPoint(matrix, CDbl(IIf(a = 0, packageLow(0), packageHigh(0))), CDbl(IIf(b = 0, packageLow(1), packageHigh(1))), CDbl(IIf(c = 0, packageLow(2), packageHigh(2))))
1214                 If p(0) < leftEdge - SECTION_TOLERANCE Or p(0) > rightEdge + SECTION_TOLERANCE Or p(1) < bottomEdge - SECTION_TOLERANCE Or p(1) > topEdge + SECTION_TOLERANCE Then Exit Function
            Next c
        Next b
    Next a
1218     PackageBoxFits = True
End Function

Private Function PackageFitMatrix(ByVal matrix As Variant, ByVal outline As Variant, ByVal scaleFactor As Double) As Variant
    ' The view's rotation, the given scale, and the translation that puts the model box center at the center of the view's outline.
    Dim first As Long, rotation As Variant, rotated As Variant
1224     first = LBound(matrix)
1225     rotation = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), 0#, 0#, 0#, scaleFactor)
1226     rotated = MatrixPoint(rotation, (CDbl(packageLow(0)) + CDbl(packageHigh(0))) / 2, (CDbl(packageLow(1)) + CDbl(packageHigh(1))) / 2, (CDbl(packageLow(2)) + CDbl(packageHigh(2))) / 2)
1227     PackageFitMatrix = Array(matrix(first), matrix(first + 1), matrix(first + 2), matrix(first + 3), matrix(first + 4), matrix(first + 5), matrix(first + 6), matrix(first + 7), matrix(first + 8), (outline(0) + outline(2)) / 2 - rotated(0), (outline(1) + outline(3)) / 2 - rotated(1), 0#, scaleFactor)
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
1239     Set source = packageViews("base")
    stepLabel = currentIdentity & ": PackageSection ArrayData"
1241     matrix = source.ModelToViewTransform.ArrayData
1242     For i = 0 To 2
1243         middle(i) = (CDbl(packageLow(i)) + CDbl(packageHigh(i))) / 2
    Next i
    stepLabel = currentIdentity & ": PackageSection GetOutline"
1246     outline = source.GetOutline()
1247     leftEdge = IIf(outline(0) < outline(2), outline(0), outline(2))
1248     rightEdge = IIf(outline(0) > outline(2), outline(0), outline(2))
1249     bottomEdge = IIf(outline(1) < outline(3), outline(1), outline(3))
1250     topEdge = IIf(outline(1) > outline(3), outline(1), outline(3))
1251     If PackageBoxFits(matrix, outline) Then
1252         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line mapped through the base view transform (the model box lands inside the outline " & NumberList(outline) & ")"
    Else
        ' The transform does not map model meters to sheet meters (it may be view-local): the mapping is derived from the outline instead. Its rotation
        ' is the transform's, its scale the view's own, and its translation puts the model box center at the center of the outline.
1256         RecordMitigation "drawing-section-outline-fit", True, True
    stepLabel = currentIdentity & ": PackageSection ScaleDecimal"
1258         fitted = PackageFitMatrix(matrix, outline, CDbl(source.ScaleDecimal))
1259         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: the base view transform puts the model box outside the outline " & NumberList(outline) & "; mapping from the outline instead: rotation of the transform, scale " & NumberList(Array(fitted(12))) & " (the view's), translation " & NumberList(Array(fitted(9), fitted(10))) & " m"
1260         If Not PackageBoxFits(fitted, outline) Then Err.Raise 5, , "The model box does not land inside the view outline " & NumberList(outline) & " even when mapped from it: the section line cannot be placed"
1261         matrix = fitted
1262         fallbackSuccesses("drawing-section-outline-fit") = fallbackSuccesses("drawing-section-outline-fit") + 1
    End If
1264     For side = 0 To 1
1265         For i = 0 To 2
1266             point(i) = middle(i)
        Next i
1268         point(cutAxis) = coordinate * 0.001
1269         point(lineAxis) = IIf(side = 0, packageLow(lineAxis), packageHigh(lineAxis))
1270         endPoint(side) = MatrixPoint(matrix, point(0), point(1), point(2))
    Next side
1272     If vertical Then
1273         If Abs(endPoint(0)(0) - endPoint(1)(0)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not vertical in the base view (its ends are at x = " & NumberList(Array(endPoint(0)(0), endPoint(1)(0))) & " m)"
1274         firstX = endPoint(0)(0)
1275         secondX = endPoint(0)(0)
1276         firstY = bottomEdge - SECTION_MARGIN
1277         secondY = topEdge + SECTION_MARGIN
    Else
1279         If Abs(endPoint(0)(1) - endPoint(1)(1)) > 0.000000001 Then Err.Raise 5, , "The " & letter & " section line is not horizontal in the base view (its ends are at y = " & NumberList(Array(endPoint(0)(1), endPoint(1)(1))) & " m)"
1280         firstX = leftEdge - SECTION_MARGIN
1281         secondX = rightEdge + SECTION_MARGIN
1282         firstY = endPoint(0)(1)
1283         secondY = endPoint(0)(1)
    End If
1285     placeX = fractionX * packageSheetW
1286     placeY = fractionY * packageSheetH
    stepLabel = currentIdentity & ": PackageSection GetName2"
1288     callInputs = "section " & letter & " line(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & " in " & source.GetName2() & ", cut normal " & PackageAxisText(cutAxis) & ", view at(m)=" & NumberList(Array(placeX, placeY))
    stepLabel = currentIdentity & ": PackageSection ActivateView"
1290     If Not drawingInterface.ActivateView(source.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1292     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection CreateLine" & " " & apiInputs & " " & callInputs
1294     Set segment = doc.SketchManager.CreateLine(firstX, firstY, 0#, secondX, secondY, 0#)
1295     Require segment, "The section line was not created: " & callInputs
    ' The end points as SolidWorks reports them, logged beside the ones asked for (never a failure on its own: it tells whether a view's sketch takes sheet coordinates).
1297     readText = ""
1298     On Error Resume Next
1299     Set sketchLine = segment
    stepLabel = currentIdentity & ": PackageSection GetStartPoint2"
1301     Set lineStart = sketchLine.GetStartPoint2()
    stepLabel = currentIdentity & ": PackageSection GetEndPoint2"
1303     Set lineEnd = sketchLine.GetEndPoint2()
    stepLabel = currentIdentity & ": PackageSection X"
1305     readText = NumberList(Array(lineStart.X, lineStart.Y, lineEnd.X, lineEnd.Y))
1306     If Err.Number <> 0 Then
1307         readText = ""
1308         Err.Clear
    End If
1310     On Error GoTo 0
1311     If Len(readText) = 0 Then
1312         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line end points could not be read back"
    Else
1314         AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section line asked at(m)=" & NumberList(Array(firstX, firstY, secondX, secondY)) & ", SolidWorks reports " & readText
    End If
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1317     If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then
        ' The new line is normally still selected; when it is not, select it.
1319         RecordMitigation "drawing-section-line-reselect", True, True
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1321         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": PackageSection Select4" & " " & apiInputs & " " & callInputs
1323         If Not segment.Select4(False, doc.SelectionManager.CreateSelectData()) Then Err.Raise 5, , "The section line could not be selected: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSelectedObjectCount2"
1325         If doc.SelectionManager.GetSelectedObjectCount2(-1) <> 1 Then Err.Raise 5, , CStr(doc.SelectionManager.GetSelectedObjectCount2(-1)) & " objects are selected, not the one section line: " & callInputs
1326         fallbackSuccesses("drawing-section-line-reselect") = fallbackSuccesses("drawing-section-line-reselect") + 1
    End If
    stepLabel = currentIdentity & ": PackageSection CreateSectionViewAt5" & " " & apiInputs & " " & callInputs
1329     Set created = drawingInterface.CreateSectionViewAt5(placeX, placeY, 0#, letter, 0, Nothing, 0#)
1330     Require created, "CreateSectionViewAt5 returned no view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection ClearSelection2"
1332     doc.ClearSelection2 True
1333     PackageCheckScale created, "section", 0#, 0#
1334     found = PackageViewAxis(created)
    stepLabel = currentIdentity & ": PackageSection GetName2"
1336     If found <> cutAxis Then Err.Raise 5, , "The section view " & created.GetName2() & " looks along " & PackageAxisText(found) & ", not along the cut normal " & PackageAxisText(cutAxis) & ": " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetSection"
1338     Set sectionData = created.GetSection()
1339     Require sectionData, "IView.GetSection returned no section data for the new view: " & callInputs
    stepLabel = currentIdentity & ": PackageSection GetLabel"
1341     labelText = CStr(sectionData.GetLabel())
1342     If UCase$(Trim$(labelText)) <> letter Then Err.Raise 5, , "The section view reads back the label " & labelText & ", not " & letter & ": " & callInputs
1343     Set packageViews("section") = created
    stepLabel = currentIdentity & ": PackageSection GetName2"
1345     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: section view " & created.GetName2() & ", label " & labelText & ", looks along " & PackageAxisText(found)
End Sub

Private Sub PackageFinish()
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's.
    Dim listing As String
1351     If packageDimCount = 0 Then listing = DrawingReadBack(Array()) Else listing = DrawingReadBack(packageValues)
1352     If Len(listing) = 0 Then listing = "no dimensions"
1353     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing read-back: " & listing
End Sub

Private Sub PackageProperty(ByVal propertyName As String, ByVal propertyText As String)
    ' One title block field as a drawing custom property, set after the privacy blanking and read back.
    Dim manager As Object, valueText As String, resolvedText As String, wasResolved As Boolean
1359     callInputs = "property=" & propertyName
    stepLabel = currentIdentity & ": PackageProperty CustomPropertyManager"
1361     Set manager = doc.Extension.CustomPropertyManager("")
    stepLabel = currentIdentity & ": PackageProperty Add3"
1363     If manager.Add3(propertyName, swCustomInfoText, propertyText, swCustomPropertyReplaceValue) <> 0 Then Err.Raise 5, , "The title block property could not be set: " & callInputs
    stepLabel = currentIdentity & ": PackageProperty Get5"
1365     If manager.Get5(propertyName, False, valueText, resolvedText, wasResolved) = swCustomInfoGetResult_NotPresent Or (valueText <> propertyText And resolvedText <> propertyText) Then
1366         Err.Raise 5, , "The title block property reads back " & valueText & ", not " & propertyText & ": " & callInputs
    End If
1368     packageTitle(propertyName) = propertyText
End Sub

Private Sub PackageTitleCheck()
    ' A look at the title block's own notes: never claims the text is shown on the sheet when the notes do not show it.
    Dim titleBlock As Object, notes As Variant, noteItem As Variant, key As Variant, shown As Boolean, found As Boolean, names As String
1374     shown = False
1375     On Error Resume Next
    stepLabel = currentIdentity & ": PackageTitleCheck TitleBlock"
1377     Set titleBlock = packageSheetObject.TitleBlock
1378     If Err.Number <> 0 Then
1379         Err.Clear
1380         Set titleBlock = Nothing
    End If
1382     If Not titleBlock Is Nothing Then
    stepLabel = currentIdentity & ": PackageTitleCheck GetNotes"
1384         notes = titleBlock.GetNotes()
1385         If Err.Number <> 0 Then
1386             Err.Clear
1387             notes = Empty
        End If
    End If
1390     On Error GoTo 0
1391     If Not titleBlock Is Nothing Then
1392         shown = True
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1394         For Each key In packageTitle.Keys
1395             found = False
1396             If IsArray(notes) Then
1397                 For Each noteItem In notes
    stepLabel = currentIdentity & ": PackageTitleCheck GetText"
1399                     If InStr(1, CStr(noteItem.GetText()), CStr(packageTitle(key)), vbBinaryCompare) > 0 Then found = True
                Next noteItem
            End If
1402             If Not found Then shown = False
        Next key
    End If
    stepLabel = currentIdentity & ": PackageTitleCheck Keys"
1406     For Each key In packageTitle.Keys
1407         If Len(names) > 0 Then names = names & ", "
1408         names = names & CStr(key)
    Next key
1410     If Not shown Then
        ' The properties are set and read back; the sheet's title block does not show their text (no title block, or one that does not link them).
1412         RecordMitigation "title-block-property-only", True, True
1413         fallbackSuccesses("title-block-property-only") = fallbackSuccesses("title-block-property-only") + 1
1414         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set and read back; the sheet's title block notes do not show their text, so it is not claimed as shown"
    Else
1416         AppendLog currentFolder, currentIdentity, "option", 0, 0, "title block: the properties " & names & " are set, read back, and shown in the title block notes"
    End If
End Sub

Private Function PackageCount() As Long
1421     PackageCount = 10
End Function

Private Function PackageId(ByVal index As Long) As String
1425     Select Case index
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
1440     Select Case index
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
1456     PackageExtension = ".sldprt"
1457     Select Case index
        Case 9: PackageExtension = ".sldasm"
    End Select
End Function

Private Function PackageDocType(ByVal index As Long) As Long
1463     PackageDocType = swDocPART
1464     If PackageExtension(index) = ".sldasm" Then PackageDocType = swDocASSEMBLY
End Function

Private Function PackageState(ByVal index As Long) As Long
    ' 0 drawn, 1 not scripted (PackageReason says why)
1469     Select Case index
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
1484     Select Case index
    End Select
End Function

Private Sub BuildPackage(ByVal index As Long)
1489     Select Case index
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
1504     Select Case index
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
1519     PackageStart "F04a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1520     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1521     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1522     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1523     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1524     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1525     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1526     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1527     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1528     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1529     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1530     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle0()
1534     PackageProperty "Title", "F04a drawing"
1535     PackageProperty "DrawnBy", "Fixture Builder"
1536     PackageTitleCheck
End Sub

Private Sub BuildPackage1()
1540     PackageStart "D04a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(40.0#, 30.0#, 30.0#)
1541     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1542     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1543     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1544     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1545     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1546     PackageDimension 40.0#, Array(0.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 0.0#)
1547     PackageDimension 30.0#, Array(0.0#, 0.0#, 0.0#), Array(0.0#, 0.0#, 30.0#)
1548     PackageDimension 5.0#, Array(40.0#, 0.0#, 0.0#), Array(40.0#, 0.0#, 5.0#)
1549     PackageDimension 25.0#, Array(0.0#, 15.0#, 5.0#), Array(25.0#, 15.0#, 5.0#)
1550     PackageSection "A", 0, 2, True, 25.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle1()
1554     PackageProperty "Title", "D04a drawing"
1555     PackageProperty "DrawnBy", "Fixture Builder"
1556     PackageTitleCheck
End Sub

Private Sub BuildPackage2()
1560     PackageStart "D06a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 10.0#)
1561     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1562     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1563     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1564     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1565     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1566     PackageDimension 60.0#, Array(0.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 0.0#)
1567     PackageDimension 40.0#, Array(0.0#, 0.0#, 10.0#), Array(0.0#, 40.0#, 10.0#)
1568     PackageDimension 10.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 10.0#)
1569     PackageDimension 20.0#, Array(0.0#, 20.0#, 10.0#), Array(20.0#, 20.0#, 10.0#)
1570     PackageDimension 20.0#, Array(60.0#, 0.0#, 10.0#), Array(60.0#, 20.0#, 10.0#)
1571     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle2()
1575     PackageProperty "Title", "D06a drawing"
1576     PackageProperty "DrawnBy", "Fixture Builder"
1577     PackageTitleCheck
End Sub

Private Sub BuildPackage3()
1581     PackageStart "P03a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1582     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1583     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1584     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1585     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1586     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1587     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1588     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1589     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1590     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1591     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1592     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle3()
1596     PackageProperty "Title", "P03a drawing"
1597     PackageProperty "DrawnBy", "Fixture Builder"
1598     PackageTitleCheck
End Sub

Private Sub BuildPackage4()
1602     PackageStart "P03b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1603     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1604     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1605     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1606     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1607     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1608     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1609     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1610     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1611     PackageDimension 10.0#, Array(-10.0#, 0.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1612     PackageDimension 15.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, 0.0#, 10.0#)
1613     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle4()
1617     PackageProperty "Title", "P03b drawing"
1618     PackageProperty "DrawnBy", "Fixture Builder"
1619     PackageTitleCheck
End Sub

Private Sub BuildPackage5()
1623     PackageStart "P07a.sldprt", Array(0.0#, 0.0#, 0.0#), Array(60.0#, 40.0#, 5.0#)
1624     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1625     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1626     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1627     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1628     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1629     PackageDimension 60.0#, Array(0.0#, 0.0#, 5.0#), Array(60.0#, 0.0#, 5.0#)
1630     PackageDimension 40.0#, Array(0.0#, 0.0#, 5.0#), Array(0.0#, 40.0#, 5.0#)
1631     PackageDimension 5.0#, Array(60.0#, 0.0#, 0.0#), Array(60.0#, 0.0#, 5.0#)
1632     PackageDimension 5.0#, Array(0.0#, 5.0#, 5.0#), Array(5.0#, 5.0#, 5.0#)
1633     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(15.0#, 5.0#, 5.0#)
1634     PackageDimension 10.0#, Array(5.0#, 5.0#, 5.0#), Array(5.0#, 15.0#, 5.0#)
1635     PackageSection "A", 0, 2, True, 5.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle5()
1639     PackageProperty "Title", "P07a drawing"
1640     PackageProperty "DrawnBy", "Fixture Builder"
1641     PackageTitleCheck
End Sub

Private Sub BuildPackage6()
1645     PackageStart "P08a.sldprt", Array(-30.0#, -30.0#, 0.0#), Array(30.0#, 30.0#, 5.0#)
1646     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1647     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1648     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1649     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1650     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1651     PackageDimension 60.0#, Array(-30.0#, 0.0#, 5.0#), Array(30.0#, 0.0#, 5.0#)
1652     PackageDimension 5.0#, Array(30.0#, 0.0#, 0.0#), Array(30.0#, 0.0#, 5.0#)
1653     PackageDimension 20.0#, Array(0.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1654     PackageDimension 40.0#, Array(-20.0#, 0.0#, 5.0#), Array(20.0#, 0.0#, 5.0#)
1655     PackageSection "A", 0, 2, True, 20.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle6()
1659     PackageProperty "Title", "P08a drawing"
1660     PackageProperty "DrawnBy", "Fixture Builder"
1661     PackageTitleCheck
End Sub

Private Sub BuildPackage7()
1665     PackageStart "P06a.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1666     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1667     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1668     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1669     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1670     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1671     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1672     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1673     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1674     PackageDimension 1.5#, Array(-10.0#, 0.0#, 10.0#), Array(-8.5#, 0.0#, 10.0#)
1675     PackageDimension 1.5#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.5#, 10.0#)
1676     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle7()
1680     PackageProperty "Title", "P06a drawing"
1681     PackageProperty "DrawnBy", "Fixture Builder"
1682     PackageTitleCheck
End Sub

Private Sub BuildPackage8()
1686     PackageStart "P06b.sldprt", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 10.0#)
1687     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1688     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1689     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1690     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1691     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1692     PackageDimension 20.0#, Array(-10.0#, -15.0#, 10.0#), Array(10.0#, -15.0#, 10.0#)
1693     PackageDimension 30.0#, Array(-10.0#, -15.0#, 10.0#), Array(-10.0#, 15.0#, 10.0#)
1694     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1695     PackageDimension 2.0#, Array(-10.0#, 0.0#, 10.0#), Array(-8.0#, 0.0#, 10.0#)
1696     PackageDimension 2.0#, Array(0.0#, -15.0#, 10.0#), Array(0.0#, -13.0#, 10.0#)
1697     PackageSection "A", 0, 2, True, 0.0#, 0.83#, 0.65#
End Sub

Private Sub BuildPackageTitle8()
1701     PackageProperty "Title", "P06b drawing"
1702     PackageProperty "DrawnBy", "Fixture Builder"
1703     PackageTitleCheck
End Sub

Private Sub BuildPackage9()
1707     PackageStart "F10a.sldasm", Array(-10.0#, -15.0#, 0.0#), Array(10.0#, 15.0#, 30.0#)
1708     PackageAssembly Array(Array("block", Array(-0.01#, -0.015#, 0.0#), Array(0.01#, 0.015#, 0.01#), Array(0.0#, 0.0#, 0.0#)), Array("pin", Array(-0.0025#, -0.0025#, 0.01#), Array(0.0025#, 0.0025#, 0.03#), Array(0.0#, 0.0#, 0.01#)))
1709     PackageSheet 2, 0, 6, 0.297#, 0.21#, 1.0#, 1.0#
1710     PackageBase "*Bottom", 1, 0, 2, 0.34#, 0.45#
1711     PackageProjected "beside", 0, 1, 0.57#, 0.45#, 0.1#, 0.45#
1712     PackageProjected "vertical", 2, 1, 0.34#, 0.8#, 0.34#, 0.12#
1713     PackageIso 1.0#, 2.0#, 0.83#, 0.2#
1714     PackageDimension 20.0#, Array(-10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 0.0#)
1715     PackageDimension 30.0#, Array(-10.0#, -15.0#, 0.0#), Array(-10.0#, 15.0#, 0.0#)
1716     PackageDimension 10.0#, Array(10.0#, -15.0#, 0.0#), Array(10.0#, -15.0#, 10.0#)
1717     PackageDimension 20.0#, Array(2.5#, 0.0#, 10.0#), Array(2.5#, 0.0#, 30.0#)
1718     PackageDimension 5.0#, Array(-2.5#, 0.0#, 30.0#), Array(2.5#, 0.0#, 30.0#)
1719     PackagePartsList 2, 0.97#, 0.95#, Array(Array("block", 1), Array("pin", 1))
End Sub

Private Sub BuildPackageTitle9()
1723     PackageProperty "Title", "F10a drawing"
1724     PackageProperty "DrawnBy", "Fixture Builder"
1725     PackageTitleCheck
End Sub

Private Function IsUnattended() As Boolean
1729     IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    Dim parent As String
    stepLabel = currentIdentity & ": EnsureFolder FolderExists"
1735     If fs.FolderExists(path) Then Exit Sub
    stepLabel = currentIdentity & ": EnsureFolder GetParentFolderName"
1737     parent = fs.GetParentFolderName(path)
1738     If Len(parent) > 0 Then EnsureFolder fs, parent
    stepLabel = currentIdentity & ": EnsureFolder CreateFolder" & " " & apiInputs & " " & callInputs
1740     fs.CreateFolder path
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
1754     On Error Resume Next
1755     If variable = "MYDOCUMENTS" Then
1756         value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
1758         value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
1759         If value = "%" & variable & "%" Then value = ""
    End If
1761     If Err.Number <> 0 Then value = ""
1762     Err.Clear
1763     EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
1768     pub = Replace(EnvText("PUBLIC"), "/", "\")
1769     Do While Len(pub) > 0 And Right$(pub, 1) = "\"
1770         pub = Left$(pub, Len(pub) - 1)
    Loop
1772     If Len(pub) = 0 Then
1773         result = "C:\FixtureBuilder"
    Else
1775         result = pub & "\Documents\FixtureBuilder"
    End If
1777     DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
1781     UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
1789     inside = (Len(user) >= 3)
1790     If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
1791     NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
1795     IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
1801     If Len(needle) > 0 Then
1802         pos = InStr(1, text, needle, vbBinaryCompare)
1803         Do While pos > 0 And Not found
1804             before = ""
1805             after = ""
1806             If pos > 1 Then before = Mid$(text, pos - 1, 1)
1807             If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
1808             If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
1809             pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
1812     WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
1817     If Len(needle) > 0 Then hit = (part = needle)
1818     If Len(needle) > 0 And Not hit Then
1819         If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
1821     SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
1826     p = LCase$(Replace(Trim$(path), "/", "\"))
1827     Do While Len(p) > 0 And Right$(p, 1) = "\"
1828         p = Left$(p, Len(p) - 1)
    Loop
1830     NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
1834     LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
1839     If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
1840     UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
1844     PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
1851     t = Trim$(path)
1852     DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
1862     p = NormalPath(path)
1863     profile = NormalPath(EnvText("USERPROFILE"))
1864     names(0) = LCase$(EnvText("USERNAME"))
1865     names(1) = LeafOf(profile)
1866     machines(0) = LCase$(EnvText("COMPUTERNAME"))
1867     machines(1) = LCase$(EnvText("USERDOMAIN"))
1868     machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
1869     roots(0) = NormalPath(EnvText("OneDrive"))
1870     roots(1) = NormalPath(EnvText("OneDriveCommercial"))
1871     roots(2) = NormalPath(EnvText("OneDriveConsumer"))
1872     roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
1873     parts = Split(p, "\")
1874     If identity Then
1875         If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
1877     If Len(why) = 0 And identity Then
1878         For k = 0 To 3
1879             If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
1882     If Len(why) = 0 And identity Then
1883         For k = 0 To 1
1884             If Len(names(k)) > 0 Then
1885                 For i = 0 To UBound(parts)
1886                     If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
1891     If Len(why) = 0 And identity Then
1892         For k = 0 To 2
1893             For i = 0 To UBound(parts)
1894                 If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
1898     If Len(why) = 0 And identity Then
1899         For i = 0 To UBound(parts)
1900             If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
1903     If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
1904     If Len(why) = 0 Then
1905         For i = 0 To UBound(parts) - 1
1906             If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
1911     If Len(why) = 0 Then
1912         If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
1914     PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
1919     why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
1920     If Len(why) = 0 Then
1921         PersonalPathReason = ""
    Else
1923         PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
1929     why = PersonalWhy(path, True)
1930     If Len(why) = 0 Then
1931         PersonalTemplateReason = ""
    Else
1933         PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
1941     For i = 1 To Len(text)
1942         ch = Mid$(text, i, 1)
1943         If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
1944         result = result & ch
    Next i
1946     EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
1951     RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
1957     CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
1963     result = text
1964     If Len(needle) > 0 Then
1965         If NameInsideComponents(LCase$(needle)) Then
1966             regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
1967             result = regex.Replace(result, "$1" & marker)
        Else
1969             regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
1970             result = regex.Replace(result, "$1" & marker)
        End If
    End If
1973     ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
1984     tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
1985     exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
1986     result = text
1987     Set regex = CreateObject("VBScript.RegExp")
1988     regex.Global = True
1989     regex.IgnoreCase = True
1990     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
1991     result = regex.Replace(result, "$1<user>$2<path>")
1992     regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
1993     result = regex.Replace(result, "$1<user>")
1994     roots(0) = EnvText("USERPROFILE")
1995     roots(1) = EnvText("OneDrive")
1996     roots(2) = EnvText("OneDriveCommercial")
1997     roots(3) = EnvText("MYDOCUMENTS")
1998     roots(4) = EnvText("OneDriveConsumer")
1999     For k = 0 To 4
2000         If Len(roots(k)) > 0 Then
2001             regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2002             result = regex.Replace(result, "<user>$1<path>")
2003             regex.Pattern = RootPattern(roots(k))
2004             result = regex.Replace(result, "<user>")
        End If
    Next k
2007     names(0) = EnvText("USERNAME")
2008     names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
2010     If Len(names(1)) > Len(names(0)) Then
2011         swap = names(0)
2012         names(0) = names(1)
2013         names(1) = swap
    End If
2015     machines(0) = EnvText("COMPUTERNAME")
2016     machines(1) = EnvText("USERDOMAIN")
2017     machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
2018     For k = 0 To 1
2019         result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
2021     For k = 0 To 2
2022         result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
2024     regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
2025     result = regex.Replace(result, "$1<share>")
2026     PrivacyScrub = result
End Function

Private Function EmptiedLine() As String
    ' "" unless the sweep had to empty or delete a text file it could not clean: then the volunteer is told the zip is incomplete.
2031     If sweepEmptiedCount > 0 Then EmptiedLine = vbLf & CStr(sweepEmptiedCount) & " file(s) could not be cleaned and were emptied: " & sweepEmptied
End Function

Private Function ZipReady(ByVal zipPath As String) As Boolean
    ' The zip exists and holds something (an empty zip is 22 bytes).
    Dim fs As Object
2037     On Error Resume Next
2038     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipReady FileExists"
2040     ZipReady = fs.FileExists(zipPath)
    stepLabel = currentIdentity & ": ZipReady GetFile"
2042     If ZipReady Then ZipReady = (fs.GetFile(zipPath).Size > 22)
2043     If Err.Number <> 0 Then ZipReady = False
2044     Err.Clear
End Function

Private Function ZipErrorHead(ByVal errorFile As String) As String
    ' The first 300 characters of the PowerShell error file, one line, or "no error text".
    Dim fs As Object, stream As Object, text As String
2050     On Error Resume Next
2051     Set fs = CreateObject("Scripting.FileSystemObject")
2052     If fs.FileExists(errorFile) Then
2053         Set stream = fs.OpenTextFile(errorFile, 1)
2054         text = stream.ReadAll
2055         stream.Close
    End If
2057     text = Trim$(Replace(Replace(text, vbCr, " "), vbLf, " "))
2058     If Len(text) > 300 Then text = Left$(text, 300)
2059     If Len(text) = 0 Then text = "no error text"
2060     ZipErrorHead = PrivacyScrub(text)
2061     Err.Clear
End Function

Private Sub ZipRemoveOld(ByVal folder As String)
    ' An old zip or error file of the same name (a manual Send to, an earlier run) never counts and is never shown.
    Dim fs As Object
2067     On Error Resume Next
2068     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2070     If fs.FileExists(folder & ".zip") Then fs.DeleteFile folder & ".zip", True
    stepLabel = currentIdentity & ": ZipRemoveOld FileExists"
2072     If fs.FileExists(folder & "-zip-error.txt") Then fs.DeleteFile folder & "-zip-error.txt", True
2073     Err.Clear
End Sub

Private Function ZipPowerShell(ByVal folder As String, ByVal errorFile As String) As Boolean
    ' Compress-Archive; a failure is written to errorFile (ASCII) and exits 1. True only if the exit code is 0, the zip exists and holds something,
    ' and no error file was written. The old zip and error file are deleted first.
    Dim command As String, quotedFolder As String, quotedZip As String, quotedError As String, code As Long, fs As Object
2080     ZipRemoveOld folder
2081     quotedFolder = Replace(folder, "'", "''")
2082     quotedZip = Replace(folder & ".zip", "'", "''")
2083     quotedError = Replace(errorFile, "'", "''")
2084     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "try { Compress-Archive -LiteralPath '" & quotedFolder & "' -DestinationPath '" & quotedZip & "' -Force -ErrorAction Stop } " & _
        "catch { $_ | Out-File -LiteralPath '" & quotedError & "' -Encoding ASCII; exit 1 }" & Chr$(34)
    stepLabel = currentIdentity & ": ZipPowerShell Run"
2088     code = CreateObject("WScript.Shell").Run(command, 0, True)
2089     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ZipPowerShell FileExists"
2091     ZipPowerShell = (code = 0) And ZipReady(folder & ".zip") And Not fs.FileExists(errorFile)
End Function

Private Function ZipWithShell(ByVal folder As String) As Boolean
    ' In-process zip: an empty zip file, then Shell.Application copies the folder into it. The copy is asynchronous: wait until the
    ' folder's items are all inside, the zip stops growing, or about 120 seconds pass.
    Dim fs As Object, stream As Object, shellObject As Object, zipSpace As Object, parentSpace As Object, innerSpace As Object
    Dim zipPath As String, wanted As Long, started As Date, size As Double, lastSize As Double, steady As Long, pause As Double, complete As Boolean
2099     On Error GoTo Failed
2100     zipPath = folder & ".zip"
2101     Set fs = CreateObject("Scripting.FileSystemObject")
2102     ZipRemoveOld folder
    stepLabel = currentIdentity & ": ZipWithShell CreateTextFile" & " " & apiInputs & " " & callInputs
2104     Set stream = fs.CreateTextFile(zipPath, True)
    stepLabel = currentIdentity & ": ZipWithShell Write"
2106     stream.Write "PK" & Chr(5) & Chr(6) & String(18, 0)
    stepLabel = currentIdentity & ": ZipWithShell Close"
2108     stream.Close
2109     Set shellObject = CreateObject("Shell.Application")
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2111     Set parentSpace = shellObject.Namespace(CVar(fs.GetParentFolderName(folder)))
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2113     wanted = shellObject.Namespace(CVar(folder)).Items.Count
    stepLabel = currentIdentity & ": ZipWithShell Namespace"
2115     Set zipSpace = shellObject.Namespace(CVar(zipPath))
    stepLabel = currentIdentity & ": ZipWithShell CopyHere"
2117     zipSpace.CopyHere parentSpace.ParseName(fs.GetFileName(folder))
2118     started = Now
2119     lastSize = -1
2120     Do While DateDiff("s", started, Now) < 120
2121         pause = Timer + 0.25
2122         Do While Timer >= pause - 0.25 And Timer < pause
2123             DoEvents
        Loop
2125         size = 0
    stepLabel = currentIdentity & ": ZipWithShell FileExists"
2127         If fs.FileExists(zipPath) Then size = fs.GetFile(zipPath).Size
    stepLabel = currentIdentity & ": ZipWithShell Count"
2129         If zipSpace.Items.Count >= 1 Then
    stepLabel = currentIdentity & ": ZipWithShell Item"
2131             Set innerSpace = zipSpace.Items.Item(0).GetFolder
2132             If Not innerSpace Is Nothing Then
    stepLabel = currentIdentity & ": ZipWithShell Count"
2134                 If innerSpace.Items.Count >= wanted And size > 22 Then
2135                     If size = lastSize Then steady = steady + 1 Else steady = 0
2136                     If steady >= 8 Then
2137                         complete = True
2138                         Exit Do
                    End If
                End If
            End If
        End If
2143         lastSize = size
    Loop
    ' Only if every item arrived and the zip stopped growing; a timeout part way is not a zip.
2146     ZipWithShell = complete And ZipReady(zipPath)
2147     Exit Function
Failed:
2149     ZipWithShell = False
End Function

Private Function ZipMitigationLine() As String
    ' A `mitigations:` line of the zip step alone (the recipes' lines are written before the zip).
    Dim itemName As Variant, text As String
2155     For Each itemName In Array("zip-verify-retry", "zip-shell-application")
    stepLabel = currentIdentity & ": ZipMitigationLine Exists"
2157         If mitigations.Exists(CStr(itemName)) Then
2158             If Len(text) > 0 Then text = text & " "
2159             text = text & CStr(itemName) & "=" & CStr(mitigations(itemName)) & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2162     ZipMitigationLine = "mitigations: " & text
End Function

Private Function MakeZip(ByVal folder As String) As Boolean
    ' folder & ".zip" for the run. Compress-Archive is checked by looking for the file and the error file, not by its exit code alone (field
    ' 2026.11.24.3: exit code 0 and no zip). An old zip or error file is deleted first and before every attempt. Then: all documents closed and a
    ' second Compress-Archive with its error text kept (zip-verify-retry), then a zip written in-process (zip-shell-application). Never raises: the
    ' finish message tells the person what to do by hand. The mitigations are logged in a line of their own.
    Dim zipPath As String, errorFile As String
2171     zipPath = folder & ".zip"
2172     errorFile = folder & "-zip-error.txt"
2173     On Error Resume Next
2174     ZipRemoveOld folder
2175     If ZipPowerShell(folder, errorFile) Then MakeZip = True: Exit Function
2176     Err.Clear
2177     AppendLog folder, "setup", "zip", 0, 0, "zip: no zip was written; " & ZipErrorHead(errorFile)
2178     RecordMitigation "zip-verify-retry", True, True
    stepLabel = currentIdentity & ": MakeZip CloseAllDocuments"
2180     app.CloseAllDocuments True
2181     Err.Clear
2182     If ZipPowerShell(folder, errorFile) Then
2183         fallbackSuccesses("zip-verify-retry") = fallbackSuccesses("zip-verify-retry") + 1
2184         AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: the second Compress-Archive wrote the zip"
2185         AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
2186         MakeZip = True: Exit Function
    End If
2188     Err.Clear
2189     AppendLog folder, "setup", "zip", 0, 0, "zip-verify-retry: still no zip; " & ZipErrorHead(errorFile)
2190     RecordMitigation "zip-shell-application", True, True
2191     If ZipWithShell(folder) Then
2192         fallbackSuccesses("zip-shell-application") = fallbackSuccesses("zip-shell-application") + 1
2193         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: Shell.Application wrote the zip"
2194         MakeZip = True
    Else
2196         Err.Clear
2197         AppendLog folder, "setup", "zip", 0, 0, "zip-shell-application: no zip either; the folder is complete, the person zips it by hand"
    End If
2199     AppendLog folder, "setup", "zip", 0, 0, ZipMitigationLine()
End Function

Private Function CountStatus(ByVal status As String) As Long
    Dim needle As String
2204     needle = """status"":" & Quote(status) & ",""error"""
2205     CountStatus = (Len(resultRows) - Len(Replace(resultRows, needle, ""))) \ Len(needle)
End Function

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
2211     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
2212     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
2217     On Error GoTo Failed
    stepLabel = currentIdentity & ": TryTopologySelect Select4" & " " & apiInputs & " " & callInputs
2219     TryTopologySelect = topology.Select4(appendSelection, data)
2220     Exit Function
Failed:
2222     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' Mitigations log on every revision (SolidWorks 2023 hit the 2026 failures too).
2227     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
2228     mitigations(itemName) = mitigations(itemName) + 1
2229     If primaryFailed Then
2230         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
2231         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
2232         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
2238     For Each itemName In mitigations.Keys
2239         If Len(entries) > 0 Then entries = entries & " "
2240         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
2241         If primaryFailures.Exists(itemName) Then
2242             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
2245     If Len(entries) = 0 Then entries = "none"
2246     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
2251     For Each itemName In mitigations.Keys
2252         If Len(entries) > 0 Then entries = entries & ","
2253         counts = "{""count"":" & CStr(mitigations(itemName))
2254         If primaryFailures.Exists(itemName) Then
2255             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
2257         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
2259     MitigationJson = "{" & entries & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
2264     Set fs = CreateObject("Scripting.FileSystemObject")
2265     If Len(tried) > 0 Then tried = tried & "; "
2266     tried = tried & path
    stepLabel = currentIdentity & ": TryTemplate FileExists"
2268     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
2275     Set fs = CreateObject("Scripting.FileSystemObject")
2276     Select Case kind
        Case "part"
2278             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
2280             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
2282             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
2284     If Len(override) > 0 Then
2285         candidate = TryTemplate(override, tried)
2286         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2289     defaultTemplate = app.GetUserPreferenceStringValue(preference)
2290     If Len(defaultTemplate) > 0 Then
2291         candidate = TryTemplate(defaultTemplate, tried)
2292         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": ResolveTemplate GetUserPreferenceStringValue"
2295     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": ResolveTemplate GetExecutablePath"
2297     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2299     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2301     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2303     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": ResolveTemplate GetExtensionName"
2305     extension = fs.GetExtensionName(filename)
2306     For Each folder In Split(folders, ";")
2307         folder = Trim$(CStr(folder))
2308         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2310             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
2311             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2313             match = fs.BuildPath(folder, "*." & extension)
2314             If Len(tried) > 0 Then tried = tried & "; "
2315             tried = tried & match
    stepLabel = currentIdentity & ": ResolveTemplate FolderExists"
2317             If fs.FolderExists(folder) Then
2318                 match = Dir$(match)
2319                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": ResolveTemplate BuildPath"
2321                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
2322                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
2323                     match = Dir$()
                Loop
            End If
        End If
    Next folder
2328     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
2332     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveFile SaveAs"
2338     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
2339     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
2340     ExportGuard path
2341     RecordReadback
End Sub

Private Sub ExportGuard(ByVal path As String)
    ' Right after SolidWorks writes a DXF or a PDF the builder made: a DXF is text and is scrubbed like one; a PDF is scanned for the names (not
    ' rewritten). A PDF with a name in it, a file over 4 MB (too large to check) or one that cannot be read is deleted and the row fails. The
    ' .sld* files are compressed and are not scanned (the stamp in them is documented); a STEP file has its own guard.
    Dim fs As Object, ext As String, text As String, cleaned As String, problem As String
2349     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportGuard GetExtensionName"
2351     ext = LCase$(fs.GetExtensionName(path))
2352     If ext <> "dxf" And ext <> "pdf" Then Exit Sub
    stepLabel = currentIdentity & ": ExportGuard FileExists"
2354     If Not fs.FileExists(path) Then Exit Sub
2355     On Error Resume Next
2356     If ext = "dxf" Then
2357         text = SweepRead(path)
2358         If Err.Number = 0 Then
2359             cleaned = PrivacyScrub(text)
2360             If cleaned <> text Then SweepWrite path, cleaned
        End If
    ElseIf StrayHasNeedle(path) Then
2363         problem = "carried a personal name"
    End If
2365     If Err.Number <> 0 Then
2366         problem = "could not be checked"
2367         If InStr(Err.Description, "size cap") > 0 Then problem = "too large to check (over 4 MB)"
    End If
2369     Err.Clear
2370     On Error GoTo 0
2371     If Len(problem) > 0 Then
2372         If privateRun And ext = "pdf" And problem = "carried a personal name" Then
            ' Agreed at the run folder box (drawings package): the drawing stays, private.
2374             privateKept = True
    stepLabel = currentIdentity & ": ExportGuard GetFileName"
2376             privateKeptNames = privateKeptNames & "|" & LCase$(fs.GetFileName(path)) & "|"
2377             Exit Sub
        End If
2379         If Not SweepDelete(fs, path) Then SweepTruncate fs, path
2380         Err.Raise 5, , "privacy: " & ext & " " & problem
    End If
End Sub

Private Function SummaryStatus(ByVal field As Long) As String
    ' Ours (Fixture Builder), blank, or written by SolidWorks. Never a value that is not ours.
    Dim value As String, result As String
2387     On Error Resume Next
    stepLabel = currentIdentity & ": SummaryStatus SummaryInfo"
2389     value = CStr(doc.SummaryInfo(field))
2390     If Err.Number <> 0 Then
2391         Err.Clear
2392         result = "not read"
    ElseIf Len(Trim$(value)) = 0 Then
2394         result = "blank"
    ElseIf value = NEUTRAL_VALUE Then
2396         result = NEUTRAL_VALUE
    Else
2398         result = "set by SolidWorks (redacted)"
    End If
2400     SummaryStatus = result
End Function

Private Function StatusRank(ByVal status As String) As Long
    Dim rank As Long
2405     Select Case status
        Case "blank": rank = 1
        Case NEUTRAL_VALUE: rank = 2
        Case "set by SolidWorks (redacted)": rank = 3
        Case Else: rank = 0
    End Select
2411     StatusRank = rank
End Function

Private Sub RecordReadback()
    Dim field As Long, status As String
2416     For field = 2 To 5
2417         status = SummaryStatus(field)
2418         If StatusRank(status) > StatusRank(rbStatus(field)) Then rbStatus(field) = status
    Next field
End Sub

Private Function ReadbackText() As String
    Dim field As Long, labels As Variant, text As String, status As String
2424     labels = Array("author", "keywords", "comment", "savedby")
2425     For field = 2 To 5
2426         status = rbStatus(field)
2427         If Len(status) = 0 Then status = "not read"
2428         text = text & " " & CStr(labels(field - 2)) & "=" & status
    Next field
2430     ReadbackText = "summary info read-back after save:" & text
End Function

Private Function NoticeStep(ByVal launched As Boolean) As String
    ' "" means Cancel: nothing is built. Otherwise the line for the log: whether the notice was shown, and the answer.
    Dim note As String
2436     If launched Then
2437         note = "user name notice: shown by the launcher, answer " & GetSetting("DutchmanFixtures", "SolidWorksBuilder", "NoticeAnswer", "OK")
    ElseIf IsUnattended() Then
2439         note = "user name notice: not shown (unattended run)"
    ElseIf MsgBox(UserNameNotice(), vbOKCancel + vbInformation, "SolidWorks fixtures") = vbOK Then
2441         note = "user name notice: shown, answer OK"
    End If
2443     NoticeStep = note
End Function

Private Function SweepText(ByVal path As String, ByVal charset As String) As String
    Dim stream As Object, text As String
2448     Set stream = CreateObject("ADODB.Stream")
2449     stream.Type = 2
2450     stream.Charset = charset
2451     stream.Open
2452     stream.LoadFromFile path
2453     text = stream.ReadText
2454     stream.Close
2455     SweepText = text
End Function

Private Function SweepReencodes(ByVal text As String, ByRef bytes As Variant) As Boolean
    ' True when the text, encoded as UTF-8, is byte for byte the file: the file really was UTF-8.
    Dim stream As Object, again As Variant, i As Long, same As Boolean
2461     Set stream = CreateObject("ADODB.Stream")
2462     stream.Type = 2
2463     stream.Charset = "utf-8"
2464     stream.Open
2465     stream.WriteText text
2466     stream.Position = 0
2467     stream.Type = 1
2468     stream.Position = 3
2469     again = stream.Read
2470     stream.Close
2471     same = (UBound(again) = UBound(bytes))
2472     If same Then
2473         For i = 0 To UBound(bytes)
2474             If again(i) <> bytes(i) Then same = False: Exit For
        Next i
    End If
2477     SweepReencodes = same
End Function

Private Function SweepRead(ByVal path As String) As String
    ' The file as text, in the encoding it was written in (left in sweepEncoding): UTF-16 or UTF-8 with a byte-order mark, UTF-8 without
    ' one, else the ANSI codepage the builder's own log is written in. A file over 4 MB, NUL bytes without a UTF-16 mark, or any decode
    ' error raises: the caller counts that as a hit (truncate or delete), never as clean.
    Dim stream As Object, bytes As Variant, size As Long, text As String, i As Long, channel As Integer
2485     Set stream = CreateObject("ADODB.Stream")
2486     stream.Type = 1
2487     stream.Open
2488     stream.LoadFromFile path
2489     size = stream.Size
2490     If size > 4194304 Then Err.Raise 5, , "over the sweep size cap"
2491     If size = 0 Then
2492         stream.Close
2493         sweepEncoding = "utf-8"
2494         SweepRead = ""
2495         Exit Function
    End If
2497     bytes = stream.Read
2498     stream.Close
2499     If size >= 2 And bytes(0) = 255 And bytes(1) = 254 Then
2500         sweepEncoding = "utf-16-le-bom"
2501         SweepRead = SweepText(path, "unicode")
2502         Exit Function
    End If
2504     If size >= 2 And bytes(0) = 254 And bytes(1) = 255 Then
2505         sweepEncoding = "utf-16-be-bom"
2506         SweepRead = SweepText(path, "unicodeFFFE")
2507         Exit Function
    End If
2509     If size >= 3 Then
2510         If bytes(0) = 239 And bytes(1) = 187 And bytes(2) = 191 Then
2511             sweepEncoding = "utf-8-bom"
2512             SweepRead = SweepText(path, "utf-8")
2513             Exit Function
        End If
    End If
2516     For i = 0 To UBound(bytes)
2517         If bytes(i) = 0 Then Err.Raise 5, , "NUL bytes without a UTF-16 byte-order mark"
    Next i
2519     text = SweepText(path, "utf-8")
2520     If SweepReencodes(text, bytes) Then
2521         sweepEncoding = "utf-8"
2522         SweepRead = text
2523         Exit Function
    End If
2525     sweepEncoding = "ansi"
2526     channel = FreeFile
2527     Open path For Binary Access Read As #channel
2528     text = Space$(LOF(channel))
2529     Get #channel, , text
2530     Close #channel
2531     SweepRead = text
End Function

Private Sub SweepWrite(ByVal path As String, ByVal text As String)
    ' Back in the encoding SweepRead found (never a different one).
    Dim stream As Object, channel As Integer, fs As Object
2537     Select Case sweepEncoding
        Case "utf-8"
2539             WriteUtf8 path, text
        Case "utf-8-bom", "utf-16-le-bom", "utf-16-be-bom"
2541             Set stream = CreateObject("ADODB.Stream")
2542             stream.Type = 2
2543             If sweepEncoding = "utf-16-le-bom" Then
2544                 stream.Charset = "unicode"
            ElseIf sweepEncoding = "utf-16-be-bom" Then
2546                 stream.Charset = "unicodeFFFE"
            Else
2548                 stream.Charset = "utf-8"
            End If
2550             stream.Open
2551             stream.WriteText text
2552             stream.SaveToFile path, 2
2553             stream.Close
        Case Else
2555             Set fs = CreateObject("Scripting.FileSystemObject")
2556             If fs.FileExists(path) Then fs.DeleteFile path, True
2557             channel = FreeFile
2558             Open path For Binary Access Write As #channel
2559             Put #channel, , text
2560             Close #channel
    End Select
End Sub

Private Function ReadLatin1(ByVal path As String, ByVal cap As Long) As String
    ' Latin-1 maps one byte to one character: the text is the file's bytes (searched, or rewritten byte for byte). Over the cap raises.
    Dim stream As Object, text As String
2567     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": ReadLatin1 Type"
2569     stream.Type = 2
    stepLabel = currentIdentity & ": ReadLatin1 Charset"
2571     stream.Charset = "iso-8859-1"
    stepLabel = currentIdentity & ": ReadLatin1 Open"
2573     stream.Open
    stepLabel = currentIdentity & ": ReadLatin1 LoadFromFile"
2575     stream.LoadFromFile path
    stepLabel = currentIdentity & ": ReadLatin1 Size"
2577     If stream.Size > cap Then Err.Raise 5, , "over the size cap"
    stepLabel = currentIdentity & ": ReadLatin1 ReadText"
2579     text = stream.ReadText
    stepLabel = currentIdentity & ": ReadLatin1 Close"
2581     stream.Close
2582     ReadLatin1 = text
End Function

Private Function BytesAsLatin1(ByVal text As String, ByVal charset As String) As String
    ' The text encoded in the charset (utf-8 or unicode = UTF-16-LE), one character per byte; any byte-order mark dropped.
    Dim stream As Object, bytes As Variant, i As Long, skip As Long, result As String
2588     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": BytesAsLatin1 Type"
2590     stream.Type = 2
    stepLabel = currentIdentity & ": BytesAsLatin1 Charset"
2592     stream.Charset = charset
    stepLabel = currentIdentity & ": BytesAsLatin1 Open"
2594     stream.Open
    stepLabel = currentIdentity & ": BytesAsLatin1 WriteText"
2596     stream.WriteText text
    stepLabel = currentIdentity & ": BytesAsLatin1 Position"
2598     stream.Position = 0
    stepLabel = currentIdentity & ": BytesAsLatin1 Type"
2600     stream.Type = 1
2601     If charset = "utf-8" Then skip = 3
2602     If charset = "unicode" Then skip = 2
    stepLabel = currentIdentity & ": BytesAsLatin1 Position"
2604     stream.Position = skip
    stepLabel = currentIdentity & ": BytesAsLatin1 Size"
2606     If stream.Size > skip Then
    stepLabel = currentIdentity & ": BytesAsLatin1 Read"
2608         bytes = stream.Read
2609         For i = 0 To UBound(bytes)
2610             result = result & ChrW(bytes(i))
        Next i
    End If
    stepLabel = currentIdentity & ": BytesAsLatin1 Close"
2614     stream.Close
2615     BytesAsLatin1 = result
End Function

Private Function AnsiAsLatin1(ByVal text As String) As String
    ' The single-byte ANSI form (empty when a character does not fit in one byte).
    Dim i As Long, result As String, ok As Boolean
2621     ok = True
2622     For i = 1 To Len(text)
2623         If AscW(Mid$(text, i, 1)) < 0 Or AscW(Mid$(text, i, 1)) > 255 Then ok = False
    Next i
2625     If ok Then
2626         For i = 1 To Len(text)
2627             result = result & ChrW(Asc(Mid$(text, i, 1)) And 255)
        Next i
    End If
2630     AnsiAsLatin1 = result
End Function

Private Function AsciiLower(ByVal text As String) As String
    ' Only A-Z become a-z (LCase$ on the bytes of a file would also change the bytes C0 to DE, which are parts of other characters).
    Dim code As Long
2636     For code = 65 To 90
2637         text = Replace(text, Chr$(code), Chr$(code + 32), 1, -1, vbBinaryCompare)
    Next code
2639     AsciiLower = text
End Function

Private Function NeedleInBytes(ByVal data As String, ByVal needle As String, ByVal wide As Boolean, ByVal word As Boolean) As Boolean
    ' The needle's bytes (one character each) in the file's bytes (the data and the needle with A-Z folded): a word-matched needle (word, decided
    ' on the DECODED name, never on its encoded bytes) with no ASCII letter or digit next to it, any other with a path separator on both sides.
    ' A UTF-16 character is two bytes, so "next to" is two bytes there.
    Dim pos As Long, unit As Long, before As String, after As String, found As Boolean
2647     unit = 1
2648     If wide Then unit = 2
2649     If Len(needle) > 0 Then
2650         pos = InStr(1, data, needle, vbBinaryCompare)
2651         Do While pos > 0 And Not found
2652             before = ""
2653             after = ""
2654             If pos > unit Then before = Mid$(data, pos - unit, 1)
2655             If pos + Len(needle) <= Len(data) Then after = Mid$(data, pos + Len(needle), 1)
2656             If word Then
2657                 If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            Else
2659                 If (before = "\" Or before = "/") And (after = "\" Or after = "/") Then found = True
            End If
2661             pos = InStr(pos + 1, data, needle, vbBinaryCompare)
        Loop
    End If
2664     NeedleInBytes = found
End Function

Private Function StrayHasNeedle(ByVal path As String) As Boolean
    ' True when a needle (the user name, the profile folder's name, the computer, domain or logon-server name) is in the file's bytes as
    ' UTF-8, UTF-16-LE or ANSI. A file over 4 MB or one that cannot be read raises.
    ' Each name is tried as written, lower-cased and upper-cased (Unicode-aware), so a Cyrillic name in another case is found too.
    Dim data As String, words(0 To 4) As String, k As Long, hit As Boolean, word As String, forms(0 To 2) As String, f As Long, isWord As Boolean
2672     data = AsciiLower(ReadLatin1(path, 4194304))
2673     words(0) = EnvText("USERNAME")
2674     words(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
2675     words(2) = EnvText("COMPUTERNAME")
2676     words(3) = EnvText("USERDOMAIN")
2677     words(4) = Replace(EnvText("LOGONSERVER"), "\", "")
2678     For k = 0 To 4
2679         word = words(k)
2680         If Len(word) > 0 Then
2681             isWord = NameInsideComponents(LCase$(word))
2682             forms(0) = word
2683             forms(1) = LCase$(word)
2684             forms(2) = UCase$(word)
2685             For f = 0 To 2
2686                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "utf-8")), False, isWord) Then hit = True
2687                 If NeedleInBytes(data, AsciiLower(BytesAsLatin1(forms(f), "unicode")), True, isWord) Then hit = True
2688                 If Len(AnsiAsLatin1(forms(f))) > 0 Then
2689                     If NeedleInBytes(data, AsciiLower(AnsiAsLatin1(forms(f))), False, isWord) Then hit = True
                Else
2691                     sweepAnsiSkipped = True        ' the codepage cannot hold it: never read as "matches nothing" in silence (PrivacySweep notes it)
                End If
            Next f
        End If
    Next k
2696     StrayHasNeedle = hit
End Function

Private Function SweepDelete(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
2701     For attempt = 1 To 3
2702         If Not done Then
2703             On Error Resume Next
2704             Err.Clear
2705             If fs.FileExists(path) Then fs.DeleteFile path, True
2706             done = (Err.Number = 0 And Not fs.FileExists(path))
2707             Err.Clear
2708             On Error GoTo 0
        End If
    Next attempt
2711     SweepDelete = done
End Function

Private Function SweepTruncate(ByVal fs As Object, ByVal path As String) As Boolean
    Dim attempt As Long, done As Boolean
2716     For attempt = 1 To 3
2717         If Not done Then
2718             On Error Resume Next
2719             Err.Clear
2720             fs.CreateTextFile(path, True).Close
2721             done = (Err.Number = 0)
2722             Err.Clear
2723             On Error GoTo 0
        End If
    Next attempt
2726     SweepTruncate = done
End Function

Private Sub SweepNote(ByRef notes As String, ByVal note As String)
2730     If Len(notes) > 0 Then notes = notes & " | "
2731     notes = notes & note
End Sub

Private Sub SweepStray(ByVal fs As Object, ByVal path As String, ByVal fileName As String, ByVal ext As String, ByRef notes As String)
    ' A file that is not text and not one the builder made (named in results.json, or the log): its bytes are searched for the needles and
    ' it is deleted on a hit, a cap or an error.
    Dim hit As Boolean, why As String
    ' Case-insensitive: SolidWorks writes .SLDPRT where the row says .sldprt, and that is still the builder's own file. Its own PDF is still
    ' scanned (never rewritten); the .sld* files are compressed and are not.
2740     If InStr(1, resultRows, Chr$(34) & fileName & Chr$(34), vbTextCompare) > 0 And ext <> "pdf" Then Exit Sub
2741     If InStr("|sldprt|sldasm|slddrw|step|dxf|zip|", "|" & ext & "|") > 0 And Len(resultRows) = 0 Then Exit Sub
2742     why = "stray file, name found"
2743     On Error Resume Next
2744     hit = StrayHasNeedle(path)
2745     If Err.Number <> 0 Then
2746         hit = True
2747         why = "stray file, unreadable"
2748         If InStr(Err.Description, "size cap") > 0 Then why = "stray file, too large to check (over 4 MB)"
    End If
2750     Err.Clear
2751     On Error GoTo 0
2752     If Not hit Then Exit Sub
2753     If SweepDelete(fs, path) Then
2754         SweepNote notes, "privacy sweep: " & fileName & " removed (" & why & ")"
    ElseIf SweepTruncate(fs, path) Then
2756         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & why & ")"
    Else
2758         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepFile(ByVal fs As Object, ByVal path As String, ByRef notes As String)
    ' Scrub one file. A text file that cannot be read or written (a lock, no permission) is retried, then truncated to zero bytes, then
    ' deleted; the note says which. Lock files (~$*) and temporary files are deleted. Never raises, so the whole list is always finished.
    Dim fileName As String, ext As String, text As String, cleaned As String, attempt As Long, done As Boolean, reason As String, capped As Boolean
2766     fileName = fs.GetFileName(path)
2767     ext = LCase$(fs.GetExtensionName(path))
2768     If Left$(fileName, 2) = "~$" Or ext = "tmp" Or ext = "temp" Or ext = "partial" Then
2769         If Not SweepDelete(fs, path) Then
2770             If SweepTruncate(fs, path) Then
2771                 SweepNote notes, "privacy sweep: " & fileName & " truncated (could not be removed)"
            Else
2773                 SweepNote notes, "privacy sweep: " & fileName & " could not be removed"
            End If
        End If
2776         Exit Sub
    End If
2778     If ext = "pdf" And InStr(privateKeptNames, "|" & LCase$(fileName) & "|") > 0 Then Exit Sub        ' kept private on purpose (see ExportGuard)
2779     If InStr("|log|json|txt|csv|tsv|xml|html|htm|md|ini|cfg|yaml|yml|dxf|", "|" & ext & "|") = 0 Then
2780         SweepStray fs, path, fileName, ext, notes
2781         Exit Sub
    End If
2783     For attempt = 1 To 3
2784         If Not done Then
2785             On Error Resume Next
2786             Err.Clear
2787             text = SweepRead(path)
2788             If Err.Number = 0 Then
2789                 cleaned = PrivacyScrub(text)
2790                 If cleaned <> text Then SweepWrite path, cleaned
            End If
2792             done = (Err.Number = 0)
2793             If InStr(Err.Description, "over the sweep size cap") > 0 Then capped = True
2794             Err.Clear
2795             On Error GoTo 0
        End If
    Next attempt
2798     If done Then Exit Sub
2799     reason = "unreadable"
2800     If capped Then reason = "too large to check (over 4 MB)"
2801     sweepEmptiedCount = sweepEmptiedCount + 1
2802     If Len(sweepEmptied) > 0 Then sweepEmptied = sweepEmptied & ", "
2803     sweepEmptied = sweepEmptied & fileName
2804     If SweepTruncate(fs, path) Then
2805         SweepNote notes, "privacy sweep: " & fileName & " truncated (" & reason & ")"
    ElseIf SweepDelete(fs, path) Then
2807         SweepNote notes, "privacy sweep: " & fileName & " removed (" & reason & ")"
    Else
2809         SweepNote notes, "privacy sweep: " & fileName & " could not be cleaned or removed"
    End If
End Sub

Private Sub SweepListFailure(ByVal dirPath As String, ByRef notes As String)
    ' Any error listing a folder (access denied, a path too long): noted with the scrubbed folder name, and no zip is made (fail closed).
2815     sweepListFailed = True
2816     SweepNote notes, "privacy sweep: could not list " & PrivacyScrub(Mid$(dirPath, InStrRev(dirPath, "\") + 1))
2817     Err.Clear
End Sub

Private Sub SweepFolder(ByVal fs As Object, ByVal dirPath As String, ByRef notes As String)
    Dim item As Object, list As String, entries As Variant, i As Long, here As Object, children As Object
2822     On Error Resume Next
2823     Err.Clear
2824     Set here = fs.GetFolder(dirPath)
2825     If Err.Number = 0 Then Set children = here.Files
2826     If Err.Number = 0 Then
2827         For Each item In children
2828             list = list & item.Path & vbLf
        Next item
    End If
2831     If Err.Number <> 0 Then SweepListFailure dirPath, notes
2832     entries = Split(list, vbLf)
2833     For i = 0 To UBound(entries)
2834         If Len(entries(i)) > 0 Then SweepFile fs, CStr(entries(i)), notes
    Next i
2836     list = ""
2837     If Not here Is Nothing Then Set children = here.SubFolders
2838     If Err.Number = 0 And Not here Is Nothing Then
2839         For Each item In children
2840             list = list & item.Path & vbLf
        Next item
    End If
2843     If Err.Number <> 0 Then SweepListFailure dirPath, notes
2844     entries = Split(list, vbLf)
2845     For i = 0 To UBound(entries)
2846         If Len(entries(i)) > 0 Then SweepFolder fs, CStr(entries(i)), notes
    Next i
End Sub

Private Function PrivacySweep(ByVal folder As String) As String
    ' Before the zip: EVERY file in the output folder, listed in results.json or not. Returns the notes (files truncated or removed).
    Dim fs As Object, notes As String
2853     Set fs = CreateObject("Scripting.FileSystemObject")
2854     SweepFolder fs, folder, notes
2855     If Not fs.FolderExists(folder) Then SweepListFailure folder, notes
2856     If sweepAnsiSkipped Then
2857         SweepNote notes, "privacy sweep: ansi form not applicable (a name has characters the ANSI codepage cannot hold); UTF-8 and UTF-16 searched"
2858         sweepAnsiSkipped = False
    End If
2860     PrivacySweep = notes
End Function

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    ' swSummInfoField_e: author 2, keywords 3, comment 4, saved-by 5. The neutral name goes into author and (if SolidWorks lets a macro
    ' write it) saved-by; keywords and comment are blank. SolidWorks stamps the saving user again at SaveAs: see RecordReadback.
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2868     doc.SummaryInfo(2) = NEUTRAL_VALUE
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2870     doc.SummaryInfo(3) = ""
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2872     doc.SummaryInfo(4) = ""
2873     On Error Resume Next
    stepLabel = currentIdentity & ": BlankProperties SummaryInfo"
2875     doc.SummaryInfo(5) = NEUTRAL_VALUE
2876     Err.Clear
2877     On Error GoTo 0
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
2879     Set manager = doc.Extension.CustomPropertyManager("")
2880     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
2882         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
2884         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": BlankProperties GetConfigurationNames"
2887     configs = doc.GetConfigurationNames()
2888     If Not IsEmpty(configs) Then
2889         For Each config In configs
    stepLabel = currentIdentity & ": BlankProperties CustomPropertyManager"
2891             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
2892             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": BlankProperties Delete2"
2894                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": BlankProperties Add3"
2896                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
2904     text = Replace(text, "\", "\\")
2905     text = Replace(text, Chr$(34), "\" & Chr$(34))
2906     text = Replace(text, vbCr, "\r")
2907     text = Replace(text, vbLf, "\n")
2908     text = Replace(text, vbTab, "\t")
2909     For code = 0 To 31
2910         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
2912     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
2917     If InStr(text, "Paths tried: ") > 0 Then CleanError = PrivacyScrub(text): Exit Function
2918     Set regex = CreateObject("VBScript.RegExp")
2919     regex.Global = True
    ' A drive path, a UNC path, or a "/" that begins a word ("mid/pair/block", an instance path in a placement report, is not one).
    ' The privacy scrub runs FIRST (it knows where a personal path ends, spaces and all); the generic strip then takes a drive path to the end of
    ' the line or a quote, like the privacy tail.
2923     text = PrivacyScrub(text)
2924     regex.Pattern = "[A-Za-z]:[\\/][^""'\r\n]*"
2925     text = regex.Replace(text, "<path>")
2926     regex.Pattern = "\\\\[^\s""']+"
2927     text = regex.Replace(text, "<path>")
2928     regex.Pattern = "(^|[\s""'(\[=,;:])/[^\s""']+"
2929     CleanError = PrivacyScrub(regex.Replace(text, "$1<path>"))
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
2934     Set stream = CreateObject("ADODB.Stream")
2935     stream.Type = 2
2936     stream.Charset = "utf-8"
2937     stream.Open
2938     stream.WriteText text
2939     stream.Position = 0
2940     stream.Type = 1
2941     stream.Position = 3
2942     Set binaryStream = CreateObject("ADODB.Stream")
2943     binaryStream.Type = 1
2944     binaryStream.Open
2945     stream.CopyTo binaryStream
2946     binaryStream.SaveToFile path, 2
2947     binaryStream.Close
2948     stream.Close
End Sub

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
2954     If Not replayingPicks Then RememberPick entity, appendSelection, mark
2955     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": Pick CreateSelectData" & " " & apiInputs & " " & callInputs
2957     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Pick Mark"
2959     data.Mark = mark
    ' An edge of a drawing view is selected in that view (ISelectData.View).
    stepLabel = currentIdentity & ": Pick View"
2962     If Not pickView Is Nothing Then Set data.View = pickView
    stepLabel = currentIdentity & ": Pick SketchSegment"
2964     If TypeOf entity Is SldWorks.SketchSegment Then
2965         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Pick Select4" & " " & apiInputs & " " & callInputs
2967         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
2969         Set topology = entity
        ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
        ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
2973         before = doc.SelectionManager.GetSelectedObjectCount2(-1)
2974         selected = TryTopologySelect(topology, appendSelection, data)
2975         afterSelect = before
2976         If Not selected Then
    stepLabel = currentIdentity & ": Pick GetSelectedObjectCount2"
2978             afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
2979             callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
2980             If Select4Grew(appendSelection, before, afterSelect) Then
2981                 RecordMitigation "select4-false-but-selected", True
2982                 fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
2983                 selected = True
            End If
        End If
2986         If Not selected Then
2987             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": Pick MultiSelect2" & " " & apiInputs & " " & callInputs
2989             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
2990                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
2992             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Sub RememberPick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    ' Keep what Pick selected, for ReplayPicks. A selection that is not appended to starts a new list; more than four entities cannot be kept.
2999     If Not appendSelection Then pickCount = 0
3000     If pickCount < 0 Then Exit Sub
3001     If pickCount > 3 Then
3002         pickCount = -1
3003         Exit Sub
    End If
3005     Set pickEntities(pickCount) = entity
3006     pickAppends(pickCount) = appendSelection
3007     pickMarks(pickCount) = mark
3008     pickCount = pickCount + 1
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
3014     If appendSelection Then
3015         Select4Grew = (after = before + 1)
    Else
3017         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
3026     If Not appendSelection Then Exit Function
3027     RecordMitigation "multiselect2-append-count", True
3028     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
3029     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3030     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
3031     If after <> before + 1 Then Exit Function
3032     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
3033     AppendCountConfirms = True
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
3039     If Not IsArray(matrix) Then Exit Function
3040     first = LBound(matrix)
3041     If UBound(matrix) - first < 12 Then Exit Function
3042     For i = 0 To 12
3043         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
3045     For i = 0 To 2
3046         For j = 0 To 2
3047             dot = 0#
3048             For k = 0 To 2
3049                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
3051             expected = 0#
3052             If i = j Then expected = 1#
3053             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
3056     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
3062     first = LBound(matrix)
3063     scaleFactor = CDbl(matrix(first + 12))
3064     For j = 0 To 2
3065         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
3067     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
3072     For i = LBound(values) To UBound(values)
3073         If i > LBound(values) Then text = text & ","
3074         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
3076     NumberList = text
End Function

Private Function DrawingDocument(ByVal model As Object) As SldWorks.DrawingDoc
3080     Set DrawingDocument = model
End Function

Private Function ViewDrop(ByVal view As Object) As Long
    ' The model axis a drawing view looks along: the z column of its model-to-view rotation (row-vector
    ' convention). Round 8 (field, 34.4.0): the view beside the Top view has the rows (0,0,1), (-1,0,0),
    ' (0,-1,0), so its z column names X and its z row Y; the rotation only has to be a signed axis
    ' permutation (one +-1 and two zeros in every row and column, within 1e-9). A tilted view fails.
    Dim matrix As Variant, i As Long, j As Long, first As Long, ones As Long, zeros As Long, value As Double
    stepLabel = currentIdentity & ": ViewDrop ArrayData"
3090     matrix = view.ModelToViewTransform.ArrayData
3091     If Not MatrixUsable(matrix) Then Err.Raise 5, , "The drawing view transform is not a rotation"
3092     first = LBound(matrix)
3093     For i = 0 To 5
3094         ones = 0
3095         zeros = 0
3096         For j = 0 To 2
3097             If i < 3 Then
3098                 value = CDbl(matrix(first + 3 * i + j))
            Else
3100                 value = CDbl(matrix(first + 3 * j + (i - 3)))
            End If
3102             If Abs(Abs(value) - 1#) <= 0.000000001 Then ones = ones + 1
3103             If Abs(value) <= 0.000000001 Then zeros = zeros + 1
        Next j
3105         If ones <> 1 Or zeros <> 2 Then Err.Raise 5, , "The drawing view is not an axis-aligned view: its rotation is not a signed axis permutation: " & NumberList(matrix)
    Next i
3107     For i = 0 To 2
3108         If Abs(CDbl(matrix(first + 3 * i + 2))) > 0.5 Then ViewDrop = i
    Next i
End Function

Private Function ViewToModel(ByVal matrix As Variant, ByVal point As Variant) As Variant
    ' Undo IView.ModelToViewTransform: view = (model x R) * scale + t, R orthonormal.
    Dim first As Long, i As Long, j As Long, v(2) As Double, result(2) As Double
3115     first = LBound(matrix)
3116     For j = 0 To 2
3117         v(j) = (CDbl(point(j)) - CDbl(matrix(first + 9 + j))) / CDbl(matrix(first + 12))
    Next j
3119     For i = 0 To 2
3120         For j = 0 To 2
3121             result(i) = result(i) + v(j) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3124     ViewToModel = Array(result(0), result(1), result(2))
End Function

Private Function RotateToModel(ByVal matrix As Variant, ByVal axis As Variant) As Variant
    ' A direction from view space to model space: the rotation of ViewToModel only, no scale and no translation.
    Dim first As Long, i As Long, j As Long, result(2) As Double
3130     first = LBound(matrix)
3131     For i = 0 To 2
3132         For j = 0 To 2
3133             result(i) = result(i) + CDbl(axis(j)) * CDbl(matrix(first + 3 * i + j))
        Next j
    Next i
3136     RotateToModel = Array(result(0), result(1), result(2))
End Function

Private Function FlatPoint(ByVal point As Variant, ByVal drop As Long) As Variant
3140     Select Case drop
        Case 0: FlatPoint = Array(CDbl(point(1)), CDbl(point(2)))
        Case 1: FlatPoint = Array(CDbl(point(0)), CDbl(point(2)))
        Case Else: FlatPoint = Array(CDbl(point(0)), CDbl(point(1)))
    End Select
End Function

Private Function NearFlat(ByVal a As Variant, ByVal b As Variant) As Boolean
3148     NearFlat = Abs(CDbl(a(0)) - CDbl(b(0))) <= 0.000001 And Abs(CDbl(a(1)) - CDbl(b(1))) <= 0.000001
End Function

Private Function InsideBox(ByVal point As Variant, ByVal low As Variant, ByVal high As Variant) As Boolean
    Dim i As Long
3153     For i = 0 To 2
3154         If CDbl(point(i)) < CDbl(low(i)) - 0.000001 Or CDbl(point(i)) > CDbl(high(i)) + 0.000001 Then Exit Function
    Next i
3156     InsideBox = True
End Function

Private Function RecordPoint(ByVal record As Object, ByVal key As String, ByVal convert As Long, ByVal matrix As Variant) As Variant
    ' A record's stored point as model meters: as reported (convert = 0) or with the view transform undone (1).
    Dim stored As Variant
3162     stored = record(key)
3163     If convert = 0 Then
3164         RecordPoint = Array(CDbl(stored(0)), CDbl(stored(1)), CDbl(stored(2)))
    Else
3166         RecordPoint = ViewToModel(matrix, stored)
    End If
End Function

Private Sub AddEdgeRecords(ByVal found As Collection, ByVal raw As Variant)
    ' The line and circle records (entity and the points SolidWorks reports) of an array of IEdge.
    Dim entity As Variant, curve As Object, record As Object, parameters As Variant
3173     For Each entity In raw
    stepLabel = currentIdentity & ": AddEdgeRecords GetCurve"
3175         Set curve = entity.GetCurve()
3176         If Not curve Is Nothing Then
    stepLabel = currentIdentity & ": AddEdgeRecords IsLine"
3178             If curve.IsLine() Then
3179                 Set record = CreateObject("Scripting.Dictionary")
3180                 record("kind") = "line"
3181                 Set record("entity") = entity
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
3183                 record("p0") = entity.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords GetPoint"
3185                 record("p1") = entity.GetEndVertex().GetPoint()
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
3187                 found.Add record
            ElseIf curve.IsCircle() Then
    stepLabel = currentIdentity & ": AddEdgeRecords CircleParams"
3190                 parameters = curve.CircleParams
3191                 Set record = CreateObject("Scripting.Dictionary")
3192                 record("kind") = "circle"
3193                 Set record("entity") = entity
3194                 record("p0") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)))
                ' ICurve.CircleParams: center x, y, z, axis x, y, z, radius.
3196                 record("axis") = Array(CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)))
3197                 record("radius") = CDbl(parameters(6))
3198                 record("raw") = Array(CDbl(parameters(0)), CDbl(parameters(1)), CDbl(parameters(2)), CDbl(parameters(3)), CDbl(parameters(4)), CDbl(parameters(5)), CDbl(parameters(6)))
    stepLabel = currentIdentity & ": AddEdgeRecords Add"
3200                 found.Add record
            End If
        End If
    Next entity
End Sub

Private Function ShiftPoint(ByVal point As Variant, ByVal shift As Variant) As Variant
3207     ShiftPoint = Array(CDbl(point(0)) + CDbl(shift(0)), CDbl(point(1)) + CDbl(shift(1)), CDbl(point(2)) + CDbl(shift(2)))
End Function

Private Function ComponentFits(ByVal mine As Collection, ByVal box As Variant, ByVal shift As Variant) As Boolean
    ' Do all the points of one component's edges lie in its box (meters, box(1) low, box(2) high) once moved by `shift`?
    Dim record As Object
3213     For Each record In mine
3214         If Not InsideBox(ShiftPoint(record("p0"), shift), box(1), box(2)) Then Exit Function
3215         If record("kind") = "line" Then
3216             If Not InsideBox(ShiftPoint(record("p1"), shift), box(1), box(2)) Then Exit Function
        End If
    Next record
3219     ComponentFits = True
End Function

Private Sub AddAssemblyEdges(ByVal view As Object, ByVal components As Variant, ByVal found As Collection)
    ' The drawing view of an assembly (D19a): IView.GetVisibleEntities2 takes the component whose edges are wanted (Nothing gives a part's), so each component
    ' the view shows is asked in turn (IView.GetVisibleComponents). components(k) = Array(name, low, high, shift) in meters: the component's box in the assembly
    ' and where its own origin stands there. The reported points are taken as assembly coordinates when they all lie in that box, else as the part's own
    ' coordinates moved by the shift (mitigation drawing-assembly-edges-part-space); when neither fits, the recipe fails naming the component.
    Dim shown As Variant, component As Variant, label As String, k As Long, which As Long, raw As Variant, mine As Collection, record As Object
    Dim shift As Variant, seen As String, viewName As String, moved As Boolean, box As Variant, size As Long, shownNames As String, shownCount As Long
    stepLabel = currentIdentity & ": AddAssemblyEdges GetName2"
3230     viewName = view.GetName2()
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleComponents"
3232     shown = view.GetVisibleComponents()
3233     If Not IsArray(shown) Then Err.Raise 5, , viewName & ": GetVisibleComponents returned no components"
    ' Once per view (the caller keeps the view's edges): what SolidWorks called the components, names only.
3235     For Each component In shown
3236         If shownCount > 0 Then shownNames = shownNames & ", "
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
3238         shownNames = shownNames & CStr(component.Name2)
3239         shownCount = shownCount + 1
    Next component
3241     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing: view " & viewName & " shows " & CStr(shownCount) & " component" & IIf(shownCount = 1, "", "s") & ": " & shownNames
3242     seen = ","
3243     For Each component In shown
    stepLabel = currentIdentity & ": AddAssemblyEdges Name2"
3245         label = CStr(component.Name2)
3246         If InStr(label, "@") > 0 Then label = Left$(label, InStr(label, "@") - 1)
3247         If InStrRev(label, "/") > 0 Then label = Mid$(label, InStrRev(label, "/") + 1)
3248         size = Len(label)
3249         Do While size > 0
3250             If Mid$(label, size, 1) Like "#" Then
3251                 size = size - 1
            Else
3253                 Exit Do
            End If
        Loop
3256         If size > 0 And size < Len(label) Then
3257             If Mid$(label, size, 1) = "-" Then label = Left$(label, size - 1)
        End If
3259         which = -1
3260         For k = 0 To UBound(components)
3261             If StrComp(CStr(components(k)(0)), label, vbTextCompare) = 0 Then which = k
        Next k
3263         If which >= 0 Then
3264             box = components(which)
3265             label = CStr(components(which)(0))
3266             seen = seen & label & ","
    stepLabel = currentIdentity & ": AddAssemblyEdges GetVisibleEntities2"
3268             raw = view.GetVisibleEntities2(component, swViewEntityType_Edge)
3269             If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
3270             Set mine = New Collection
3271             AddEdgeRecords mine, raw
    stepLabel = currentIdentity & ": AddAssemblyEdges Count"
3273             If mine.Count = 0 Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges for the component " & label
3274             shift = Array(0#, 0#, 0#)
3275             moved = False
3276             If Not ComponentFits(mine, box, shift) Then
3277                 shift = box(3)
3278                 moved = True
3279                 If Not ComponentFits(mine, box, shift) Then Err.Raise 5, , viewName & ": the edge points of the component " & label & " lie outside its box in assembly coordinates and in part coordinates moved to its place"
            End If
3281             If moved Then
3282                 RecordMitigation "drawing-assembly-edges-part-space", True, True
3283                 fallbackSuccesses("drawing-assembly-edges-part-space") = fallbackSuccesses("drawing-assembly-edges-part-space") + 1
            End If
3285             For Each record In mine
3286                 record("p0") = ShiftPoint(record("p0"), shift)
3287                 If record("kind") = "line" Then record("p1") = ShiftPoint(record("p1"), shift)
3288                 If record("kind") = "circle" Then record("raw") = Array(CDbl(record("p0")(0)), CDbl(record("p0")(1)), CDbl(record("p0")(2)), CDbl(record("raw")(3)), CDbl(record("raw")(4)), CDbl(record("raw")(5)), CDbl(record("raw")(6)))
    stepLabel = currentIdentity & ": AddAssemblyEdges Add"
3290                 found.Add record
            Next record
        End If
    Next component
3294     For k = 0 To UBound(components)
3295         If InStr(seen, "," & CStr(components(k)(0)) & ",") = 0 Then Err.Raise 5, , viewName & ": the view shows no edges of the component " & CStr(components(k)(0)) & "; the view showed: " & shownNames
    Next k
End Sub

Private Function DrawingEdges(ByVal view As Object, ByVal low As Variant, ByVal high As Variant, ByRef drop As Long, ByRef spaceName As String, Optional ByVal components As Variant) As Collection
    ' The view's visible line and circle edges, flattened along its axis, in model meters. Entity
    ' coordinates are taken as model coordinates; if they do not all lie inside the model's box they
    ' are tried as view coordinates, and if that fails too the recipe fails. An assembly's view is read component by component (AddAssemblyEdges).
    Dim matrix As Variant, raw As Variant, found As Collection, record As Object
    Dim convert As Long, ok As Boolean, chosen As Long, viewName As String, axis As Variant, size As Double
    stepLabel = currentIdentity & ": DrawingEdges GetName2"
3306     viewName = view.GetName2()
    stepLabel = currentIdentity & ": DrawingEdges ArrayData"
3308     matrix = view.ModelToViewTransform.ArrayData
3309     drop = ViewDrop(view)
3310     Set found = New Collection
3311     If IsArray(components) Then
3312         AddAssemblyEdges view, components, found
    Else
    stepLabel = currentIdentity & ": DrawingEdges GetVisibleEntities2"
3315         raw = view.GetVisibleEntities2(Nothing, swViewEntityType_Edge)
3316         If Not IsArray(raw) Then Err.Raise 5, , viewName & ": GetVisibleEntities2 returned no edges"
3317         AddEdgeRecords found, raw
    End If
    stepLabel = currentIdentity & ": DrawingEdges Count"
3320     If found.Count = 0 Then Err.Raise 5, , viewName & ": none of its visible edges is a line or a circle"
3321     chosen = -1
3322     For convert = 0 To 1
3323         ok = True
3324         For Each record In found
3325             If Not InsideBox(RecordPoint(record, "p0", convert, matrix), low, high) Then ok = False
3326             If record("kind") = "line" Then
3327                 If Not InsideBox(RecordPoint(record, "p1", convert, matrix), low, high) Then ok = False
            End If
        Next record
3330         If ok Then
3331             chosen = convert
3332             Exit For
        End If
    Next convert
3335     If chosen < 0 Then Err.Raise 5, , viewName & ": the visible edge points lie outside the model box as model coordinates and as view coordinates (transform " & NumberList(matrix) & ")"
3336     spaceName = IIf(chosen = 0, "model", "view")
3337     For Each record In found
3338         record("a") = FlatPoint(RecordPoint(record, "p0", chosen, matrix), drop)
3339         If record("kind") = "line" Then record("b") = FlatPoint(RecordPoint(record, "p1", chosen, matrix), drop)
3340         If record("kind") = "circle" Then
            ' The circle's axis in model space (a view-space axis is only rotated), and whether the view looks straight down it: then it shows as a
            ' circle; otherwise (edge-on) as a straight line through its center, 2 x radius long.
3343             axis = record("axis")
3344             If chosen = 1 Then axis = RotateToModel(matrix, axis)
            ' faceOn: 1 the view looks down the axis, 0 the axis lies across the view, -1 unknown (a zero or non-unit axis, or one at an angle).
3346             size = Sqr(CDbl(axis(0)) * CDbl(axis(0)) + CDbl(axis(1)) * CDbl(axis(1)) + CDbl(axis(2)) * CDbl(axis(2)))
3347             If Abs(size - 1#) > 0.000001 Then
3348                 record("faceOn") = -1
            ElseIf Abs(Abs(CDbl(axis(drop))) - 1#) <= 0.000001 Then
3350                 record("faceOn") = 1
            ElseIf Abs(CDbl(axis(drop))) <= 0.000001 Then
3352                 record("faceOn") = 0
            Else
3354                 record("faceOn") = -1
            End If
3356             record("flatAxis") = FlatPoint(axis, drop)
        End If
    Next record
3359     Set DrawingEdges = found
End Function

Private Function PlanSingle(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Object
    ' A line whose two ends are the two points: selecting it alone dimensions its length.
    Dim record As Object
3365     For Each record In records
3366         If record("kind") = "line" Then
3367             If (NearFlat(record("a"), first) And NearFlat(record("b"), second)) Or (NearFlat(record("a"), second) And NearFlat(record("b"), first)) Then
3368                 Set PlanSingle = record
3369                 Exit Function
            End If
        End If
    Next record
End Function

Private Function CloneRecord(ByVal record As Object, ByVal rung As String) As Object
    ' A copy of an edge record marked with the mitigation name of the plan form that uses it (the cached record itself stays unmarked).
    Dim copy As Object, key As Variant
3378     Set copy = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": CloneRecord Keys"
3380     For Each key In record.Keys
3381         If IsObject(record(key)) Then
3382             Set copy(key) = record(key)
        Else
3384             copy(key) = record(key)
        End If
    Next key
3387     copy("rung") = rung
3388     Set CloneRecord = copy
End Function

Private Function PlanDiameter(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant, ByVal length As Double) As Object
    ' A circle seen face-on whose diameter the two points are the ends of: selecting it alone makes IModelDoc2.AddDimension2 add a diameter dimension.
    Dim record As Object, centre As Variant
3394     For Each record In records
3395         If record("kind") = "circle" Then
3396             If record("faceOn") = 1 Then
3397                 centre = record("a")
3398                 If Abs(2# * CDbl(record("radius")) - length) <= 0.000001 And Abs(CDbl(centre(0)) - (first(0) + second(0)) / 2#) <= 0.000001 _
                   And Abs(CDbl(centre(1)) - (first(1) + second(1)) / 2#) <= 0.000001 Then
3400                     Set PlanDiameter = CloneRecord(record, "drawing-dimension-circle-diameter")
3401                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function PlanLine(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A line through the point that is perpendicular to the measuring direction.
    Dim record As Object, a As Variant, b As Variant, runX As Double, runY As Double, size As Double, along As Double, off As Double
3411     For Each record In records
3412         If record("kind") = "line" Then
3413             a = record("a")
3414             b = record("b")
3415             runX = b(0) - a(0)
3416             runY = b(1) - a(1)
3417             size = Sqr(runX * runX + runY * runY)
3418             If size > 0.000000001 Then
3419                 If Abs(runX * ux + runY * uy) <= 0.000001 * size Then
3420                     along = ((point(0) - a(0)) * runX + (point(1) - a(1)) * runY) / (size * size)
3421                     off = Abs((point(0) - a(0)) * runY - (point(1) - a(1)) * runX) / size
3422                     If along >= -0.000000001 And along <= 1.000000001 And off <= 0.000001 Then
3423                         Set PlanLine = record
3424                         Exit Function
                    End If
                End If
            End If
        End If
    Next record
End Function

Private Function PlanReference(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle centered on the point, else a line through it that is perpendicular to the measuring direction (D05a's own choice, tried first).
    Dim record As Object
3435     For Each record In records
3436         If record("kind") = "circle" Then
3437             If NearFlat(record("a"), point) Then
3438                 Set PlanReference = record
3439                 Exit Function
            End If
        End If
    Next record
3443     Set PlanReference = PlanLine(records, point, ux, uy)
End Function

Private Function PlanRim(ByVal records As Collection, ByVal point As Variant, ByVal ux As Double, ByVal uy As Double) As Object
    ' A circle seen edge-on (its axis known to lie across the view) is the straight line through its center, 2 x radius long, perpendicular to its axis: it
    ' is a reference when the point is on that line and the measuring direction is the axis's own.
    Dim record As Object, axisFlat As Variant, centre As Variant, runX As Double, runY As Double
3450     For Each record In records
3451         If record("kind") = "circle" Then
3452             If record("faceOn") = 0 Then
3453                 centre = record("a")
3454                 axisFlat = record("flatAxis")
3455                 runX = point(0) - centre(0)
3456                 runY = point(1) - centre(1)
3457                 If Abs(-axisFlat(1) * ux + axisFlat(0) * uy) <= 0.000001 And Abs(runX * axisFlat(0) + runY * axisFlat(1)) <= 0.000001 _
                   And Abs(-runX * axisFlat(1) + runY * axisFlat(0)) <= CDbl(record("radius")) + 0.000000001 Then
3459                     Set PlanRim = CloneRecord(record, "drawing-dimension-edge-on-circles")
3460                     Exit Function
                End If
            End If
        End If
    Next record
End Function

Private Function DimensionPlan(ByVal records As Collection, ByVal first As Variant, ByVal second As Variant) As Collection
    ' The one or two edges whose selection makes SolidWorks measure the distance between two flattened points, or Nothing when the view cannot show
    ' it. D05a's own plan (a line, or two references) is tried first; the diameter and edge-on forms only when it finds nothing.
    Dim lineRecord As Object, one As Object, two As Object, dx As Double, dy As Double, length As Double
3471     dx = second(0) - first(0)
3472     dy = second(1) - first(1)
3473     length = Sqr(dx * dx + dy * dy)
3474     If length < 0.000000001 Then Err.Raise 5, , "The two dimension points coincide in the view"
3475     Set lineRecord = PlanSingle(records, first, second)
3476     If Not lineRecord Is Nothing Then
3477         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3479         DimensionPlan.Add lineRecord
3480         Exit Function
    End If
3482     Set one = PlanReference(records, first, dx / length, dy / length)
3483     Set two = PlanReference(records, second, dx / length, dy / length)
3484     If Not one Is Nothing And Not two Is Nothing Then
3485         If Not one Is two Then
3486             Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3488             DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
3490             DimensionPlan.Add two
3491             Exit Function
        End If
    End If
3494     Set lineRecord = PlanDiameter(records, first, second, length)
3495     If Not lineRecord Is Nothing Then
3496         Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3498         DimensionPlan.Add lineRecord
3499         Exit Function
    End If
3501     Set one = PlanRim(records, first, dx / length, dy / length)
3502     Set two = PlanRim(records, second, dx / length, dy / length)
3503     If one Is Nothing And two Is Nothing Then Exit Function
3504     If one Is Nothing Then Set one = PlanReference(records, first, dx / length, dy / length)
3505     If two Is Nothing Then Set two = PlanReference(records, second, dx / length, dy / length)
3506     If one Is Nothing Or two Is Nothing Then Exit Function
3507     If one("entity") Is two("entity") Then Exit Function
3508     Set DimensionPlan = New Collection
    stepLabel = currentIdentity & ": DimensionPlan Add"
3510     DimensionPlan.Add one
    stepLabel = currentIdentity & ": DimensionPlan Add"
3512     DimensionPlan.Add two
End Function

Private Function TryPick(ByVal entity As Object, ByVal appendSelection As Boolean) As Boolean
3516     On Error GoTo Failed
3517     Pick entity, appendSelection, 0
3518     TryPick = True
3519     Exit Function
Failed:
3521     TryPick = False
End Function

Private Function AddDrawingDimension(ByVal view As Object, ByVal plan As Collection, ByVal textX As Double, ByVal textY As Double, ByVal expectedMm As Double, ByVal label As String) As Double
    ' Select the planned edges in the view, add the dimension, and read its value back.
    Dim record As Object, i As Long, selected As Long, display As Object, measured As Double, kinds As String
3527     For Each record In plan
3528         If Len(kinds) > 0 Then kinds = kinds & "+"
3529         kinds = kinds & CStr(record("kind"))
    Next record
    stepLabel = currentIdentity & ": AddDrawingDimension GetName2"
3532     callInputs = label & " view=" & view.GetName2() & " edges=" & kinds & " text(m)=" & NumberList(Array(textX, textY)) & " expected(mm)=" & NumberList(Array(expectedMm))
    stepLabel = currentIdentity & ": AddDrawingDimension ActivateView"
3534     If Not drawingInterface.ActivateView(view.GetName2()) Then Err.Raise 5, , "ActivateView failed: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
3536     doc.ClearSelection2 True
3537     Set pickView = view
3538     i = 0
3539     For Each record In plan
3540         If Not TryPick(record("entity"), i > 0) Then
3541             RecordMitigation "drawing-select-entity-via-view", True, True
    stepLabel = currentIdentity & ": AddDrawingDimension SelectEntity" & " " & apiInputs & " " & callInputs
3543             If Not view.SelectEntity(record("entity"), i > 0) Then Err.Raise 5, , "IView.SelectEntity failed after the Select4 selection failed: " & callInputs
3544             fallbackSuccesses("drawing-select-entity-via-view") = fallbackSuccesses("drawing-select-entity-via-view") + 1
        End If
3546         i = i + 1
    Next record
3548     Set pickView = Nothing
    stepLabel = currentIdentity & ": AddDrawingDimension GetSelectedObjectCount2"
3550     selected = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": AddDrawingDimension Count"
3552     If selected <> plan.Count Then Err.Raise 5, , CStr(selected) & " edges are selected, not " & CStr(plan.Count) & ": " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension AddDimension2"
3554     Set display = doc.AddDimension2(textX, textY, 0#)
3555     Require display, "AddDimension2 returned no dimension: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension GetDimension2"
3557     Set dimensionValue = display.GetDimension2(0)
3558     Require dimensionValue, "The new dimension has no value object: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension SystemValue"
3560     measured = dimensionValue.SystemValue / 0.001
3561     If Abs(measured - expectedMm) > 0.000001 Then Err.Raise 5, , "The drawing dimension measured " & NumberList(Array(measured)) & " mm, not " & NumberList(Array(expectedMm)) & " mm: " & callInputs
    stepLabel = currentIdentity & ": AddDrawingDimension ClearSelection2"
3563     doc.ClearSelection2 True
3564     AddDrawingDimension = measured
End Function

Private Function DrawingReadBack(ByVal expected As Variant) As String
    ' Every display dimension in the drawing, read from the drawing, must be exactly the recipe's values.
    Dim seen As Object, view As Object, display As Object, key As String, listing As String, i As Long
3570     Set seen = CreateObject("Scripting.Dictionary")
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstView"
3572     Set view = drawingInterface.GetFirstView()
3573     Do While Not view Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetFirstDisplayDimension5"
3575         Set display = view.GetFirstDisplayDimension5()
3576         Do While Not display Is Nothing
    stepLabel = currentIdentity & ": DrawingReadBack GetDimension2"
3578             key = CStr(Round(display.GetDimension2(0).SystemValue * 1000#, 4))
3579             If Len(listing) > 0 Then listing = listing & ", "
    stepLabel = currentIdentity & ": DrawingReadBack GetName2"
3581             listing = listing & view.GetName2() & " " & key & " mm"
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
3583             If seen.Exists(key) Then
3584                 seen(key) = seen(key) + 1
            Else
    stepLabel = currentIdentity & ": DrawingReadBack Add"
3587                 seen.Add key, 1
            End If
    stepLabel = currentIdentity & ": DrawingReadBack GetNext3"
3590             Set display = display.GetNext3()
        Loop
    stepLabel = currentIdentity & ": DrawingReadBack GetNextView"
3593         Set view = view.GetNextView()
    Loop
3595     For i = LBound(expected) To UBound(expected)
3596         key = CStr(Round(CDbl(expected(i)), 4))
    stepLabel = currentIdentity & ": DrawingReadBack Exists"
3598         If Not seen.Exists(key) Then Err.Raise 5, , "The drawing is missing the dimension " & key & " mm; it holds: " & listing
3599         If seen(key) = 1 Then
    stepLabel = currentIdentity & ": DrawingReadBack Remove"
3601             seen.Remove key
        Else
3603             seen(key) = seen(key) - 1
        End If
    Next i
    stepLabel = currentIdentity & ": DrawingReadBack Count"
3607     If seen.Count > 0 Then Err.Raise 5, , "The drawing holds more dimensions than the recipe's: " & listing
3608     DrawingReadBack = listing
End Function

Private Sub ExportDrawing(ByVal path As String)
    ' A copy of the sheet as DXF (R2000, which the recipe allows); the file must exist and hold data.
    Dim previous As Long, fs As Object, failureNumber As Long, failure As String, failingStep As String
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
3615     previous = app.GetUserPreferenceIntegerValue(swDxfVersion)
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
3617     If Not app.SetUserPreferenceIntegerValue(swDxfVersion, swDxfFormat_R2000) Then Err.Raise 5, , "Cannot set the DXF version"
3618     On Error Resume Next
    stepLabel = currentIdentity & ": ExportDrawing GetUserPreferenceIntegerValue"
3620     If app.GetUserPreferenceIntegerValue(swDxfVersion) <> swDxfFormat_R2000 Then Err.Raise 5, , "The DXF version did not stay at R2000"
3621     If Err.Number = 0 Then SaveFile path
3622     failureNumber = Err.Number
3623     failure = Err.Description
3624     failingStep = stepLabel
3625     Err.Clear
    stepLabel = currentIdentity & ": ExportDrawing SetUserPreferenceIntegerValue"
3627     app.SetUserPreferenceIntegerValue swDxfVersion, previous
3628     stepLabel = failingStep
3629     On Error GoTo 0
3630     If failureNumber <> 0 Then Err.Raise failureNumber, , failure
3631     stepLabel = currentIdentity & ": DXF file check"
3632     Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": ExportDrawing FileExists"
3634     If Not fs.FileExists(path) Then Err.Raise 5, , "The DXF export wrote no file"
    stepLabel = currentIdentity & ": ExportDrawing GetFile"
3636     If fs.GetFile(path).Size = 0 Then Err.Raise 5, , "The DXF export wrote an empty file"
    stepLabel = currentIdentity & ": ExportDrawing GetFileName"
3638     AppendLog currentFolder, currentIdentity, "option", 0, 0, "drawing DXF: " & fs.GetFileName(path) & ", " & CStr(fs.GetFile(path).Size) & " bytes, DXF version R2000 (3), previous setting " & CStr(previous) & " restored; scale and text options left at the user defaults (the interop does not say what their values mean)"
End Sub
