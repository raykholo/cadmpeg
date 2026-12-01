Attribute VB_Name = "FixtureBuilderCAM"
Option Explicit
' DRAFT, not published. SolidWorks 2026 + SOLIDWORKS CAM. Tools > Macro > New, import this .bas, run main.
' Builds each CAM fixture part with the regular SolidWorks API, drives SOLIDWORKS CAM, saves <id>.sldprt + <id>.step,
' writes results.json + FixtureBuilder-CAM.log, zips the folder and says which file to send.
'
' CLEAN-ROOM STATE (read API-COVERAGE.md first): SolidWorks publishes no SOLIDWORKS CAM API reference on
' help.solidworks.com (checked 2021 to 2027, paths api/swcamapi and api/camworksapi included). So NO CAM member name is
' written in this file. Every CAM step goes through CamTry, which looks the member up in CAM_MEMBERS_FILE (a plain
' text file that someone who has read SolidWorks' own CAM API help fills in). A step with no entry is logged,
' recorded as "by_hand" and the recipe becomes "partly": the part and the STEP are still saved, BY-HAND.md finishes it.
' The file the volunteer attaches: the zip copied to their Desktop, or the zip in the output folder when the Desktop cannot be written.
Private sendPath As String
Private Const BUILDER_VERSION As String = "2026.12.01.1-cam-draft"
' Output parent folder; empty uses Public\Documents\FixtureBuilder (C:\Users\Public\Documents\FixtureBuilder).
Private Const OUTPUT_FOLDER As String = ""
' UNVERIFIED: ProgID or {GUID} of the SOLIDWORKS CAM add-in for ISldWorks.GetAddInObject. Empty = ask the person instead.
Private Const CAM_PROGID As String = ""
' File in the output parent folder that maps CAM steps to members, one "Cnn=Member.Path" per line (see API-COVERAGE.md).
Private Const CAM_MEMBERS_FILE As String = "cam-members.ini"
Private Const swDefaultTemplatePart As Long = 8
Private Const swSelFACES As Long = 2
Private Const swEndCondBlind As Long = 0
Private Const swEndCondThroughAll As Long = 1
Private Const swChamferAngleDistance As Long = 1
Private Const swFeatureFilletUniformRadius As Long = 2
Private Const swFeatureFilletPropagate As Long = 1
Private Const swWzdHole As Long = 2
Private Const swStandardISO As Long = 8
Private Const swStandardISODrillSizes As Long = 143
Private Const PI_OVER_4 As Double = 0.785398163397448

Private app As Object
Private doc As Object
Private currentId As String
Private stepLabel As String
Private runFolder As String
Private resultRows As String
Private memberMap As Object
Private camRoot As Object
Private camResult As Variant
Private camAddinKnown As Boolean
Private stepJson As String
Private handSteps As String
Private failedStep As String
Private holeNote As String
Private geometryJson As String
Private geometryProblem As String
Private readbackJson As String

Public Sub main()
    Dim target As String, fs As Object, folder As String, attempt As Long, root As String
    Dim ids As Variant, i As Long, finalMessage As String, finishText As String, zipMade As Boolean
    Dim counts As Object, camNote As String
    On Error GoTo Fatal
    currentId = "setup"
    target = OUTPUT_FOLDER
    If Len(target) = 0 Then target = DefaultRoot()
    finalMessage = PersonalReason(target)
    If Len(finalMessage) > 0 Then GoTo Cleanup
    stepLabel = "main SldWorks"
    Set app = CallByName(Application, "SldWorks", VbGet)
    Set fs = CreateObject("Scripting.FileSystemObject")
    EnsureFolder fs, target
    ' First of all: is SOLIDWORKS CAM on? Nothing is built if it is not.
    camNote = CamAddinCheck(target)
    If Left$(camNote, 4) = "STOP" Then
        finalMessage = Mid$(camNote, 6)
        GoTo Cleanup
    End If
    root = "FixtureBuilder-SolidWorksCAM-" & BUILDER_VERSION
    folder = fs.BuildPath(target, root)
    attempt = 1
    Do While fs.FolderExists(folder) Or fs.FileExists(folder & ".zip")
        attempt = attempt + 1
        root = "FixtureBuilder-SolidWorksCAM-" & BUILDER_VERSION & "-" & CStr(attempt)
        folder = fs.BuildPath(target, root)
    Loop
    stepLabel = "main CreateFolder"
    fs.CreateFolder folder
    runFolder = folder
    resultRows = ""
    WriteText folder & "\results.json", "[]"
    AppendLog "setup", "start", "Fixture Builder CAM " & BUILDER_VERSION & "; SolidWorks revision " & app.RevisionNumber() & "; personal-path check: passed"
    AppendLog "setup", "cam add-in", camNote
    AppendLog "setup", "cam members", MembersNote()
    ids = Split(RecipeList(), ",")
    For i = 0 To UBound(ids)
        RunRecipe CStr(ids(i))
    Next i
    Set counts = Nothing
    AppendLog "setup", "summary", "ok=" & CStr(CountStatus("ok")) & " partly=" & CStr(CountStatus("partly")) & " failed=" & CStr(CountStatus("failed")) & " not_scripted=" & CStr(CountStatus("not_scripted"))
    AppendLog "setup", "summary info", "SolidWorks stamps the saving user's name in each .sldprt; the STEP files and text files are scrubbed of the user name, the .sldprt files cannot be."
    stepLabel = "main Sweep"
    ScrubFolder fs, folder
    zipMade = MakeZip(folder)
    sendPath = folder & ".zip"
    If zipMade Then sendPath = DesktopCopy(sendPath)
    finishText = FinishMessage(folder, zipMade)
    AppendLog "setup", "finish", finishText
    GoTo Cleanup
Fatal:
    finalMessage = stepLabel & ": " & Err.Description
    On Error Resume Next
    If Len(runFolder) > 0 Then AppendLog currentId, stepLabel, "fatal " & CStr(Err.Number) & " " & Err.Description
    Resume Cleanup
Cleanup:
    On Error Resume Next
    Err.Clear
    If Len(finalMessage) > 0 Then
        If Not IsUnattended() Then MsgBox Scrub(finalMessage), vbExclamation, "SolidWorks CAM fixtures"
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
        If zipMade Then CreateObject("WScript.Shell").Run "explorer.exe /select,""" & sendPath & """", 1, False
        ' The box shows the real path of the file to attach (only this computer sees it); the rest of the text stays scrubbed.
        MsgBox Replace(Scrub(finishText), Scrub(sendPath), sendPath), vbInformation, "SolidWorks CAM fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
    IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

' ---------------------------------------------------------------- the add-in check (first thing main does)
Private Function CamAddinCheck(ByVal target As String) As String
    ' Returns "STOP <text>" (nothing is built) or a log note. With a ProgID, ISldWorks.GetAddInObject answers; without one the
    ' API cannot tell us, so the person is asked once (unattended runs go on and the CAM steps simply fall back to by-hand).
    Dim how As String, answer As Long
    how = "Turn it on: in SolidWorks choose Tools > Add-Ins, tick SOLIDWORKS CAM (the left box loads it now, the right box loads it at every start), " & _
        "click OK, and wait for the CAM tab (CAMManager) to appear. SOLIDWORKS CAM needs a SolidWorks Professional or Premium licence with CAM. Then run this macro again. Nothing was built."
    LoadMembers target
    camAddinKnown = False
    If Len(CAM_PROGID) > 0 Then
        stepLabel = "main GetAddInObject"
        Set camRoot = app.GetAddInObject(CAM_PROGID)
        If camRoot Is Nothing Then
            CamAddinCheck = "STOP The SOLIDWORKS CAM add-in is not loaded. " & how
        Else
            camAddinKnown = True
            CamAddinCheck = "add-in object found with GetAddInObject"
        End If
        Exit Function
    End If
    If IsUnattended() Then
        CamAddinCheck = "unattended: add-in ProgID not confirmed, load state not checked"
        Exit Function
    End If
    answer = MsgBox("Is the SOLIDWORKS CAM add-in on? (The CAM tab / CAMManager shows next to the FeatureManager tab.)" & vbLf & vbLf & _
        "Yes = go on. No = show how to turn it on and stop.", vbYesNo + vbQuestion, "SolidWorks CAM fixtures")
    If answer = vbYes Then
        CamAddinCheck = "person confirmed the add-in is on (ProgID not confirmed, so GetAddInObject was not used)"
    Else
        CamAddinCheck = "STOP " & how
    End If
End Function

Private Sub LoadMembers(ByVal target As String)
    Dim fs As Object, ts As Object, line As String, p As Long, path As String
    Set memberMap = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    path = fs.BuildPath(target, CAM_MEMBERS_FILE)
    If fs.FileExists(path) Then
        Set ts = fs.OpenTextFile(path, 1)
        Do While Not ts.AtEndOfStream
            line = Trim$(ts.ReadLine)
            p = InStr(line, "=")
            If Len(line) > 0 And Left$(line, 1) <> "#" And Left$(line, 1) <> ";" And p > 1 Then memberMap(UCase$(Trim$(Left$(line, p - 1)))) = Trim$(Mid$(line, p + 1))
        Loop
        ts.Close
    End If
    Err.Clear
End Sub

Private Function MembersNote() As String
    If memberMap.Count = 0 Then
        MembersNote = CAM_MEMBERS_FILE & " not found or empty: every CAM step falls back to by-hand (see BY-HAND.md)"
    Else
        MembersNote = CStr(memberMap.Count) & " CAM step(s) mapped in " & CAM_MEMBERS_FILE
    End If
End Function

' ---------------------------------------------------------------- recipes
Private Function RecipeList() As String
    ' The Fusion ids (portal/cam-recipes.json) plus two SolidWorks-only ids (M12a chamfer, M13a Hole Wizard holes). Files are named SW-<id>.
    RecipeList = "M01a,M01b,M01c,M01d,M01e,M01f,M02a,M02b,M03a,M03b,M04a,M04b,M05a,M05b,M06a,M06b,M07a,M07b,M08a,M08b,M09a,M09b,M10a,M11a,M11b,M12a,M13a"
End Function

Private Function NotScriptedReason(ByVal id As String) As String
    Select Case id
        Case "M03a", "M03b": NotScriptedReason = "2D Adaptive Clearing has no SOLIDWORKS CAM equivalent that the recipe names, so no operation is mapped to it (BY-HAND.md lists the nearest one for a person to decide)."
        Case "M08a", "M08b": NotScriptedReason = "Parallel finishing of the dome is a 3D strategy with no SOLIDWORKS CAM equivalent named by the recipe; no operation is mapped. SW-M07a is the dome part with its setup."
        Case "M09a", "M09b": NotScriptedReason = "Scallop finishing has no SOLIDWORKS CAM equivalent named by the recipe; no operation is mapped. SW-M07a is the dome part with its setup."
        Case Else: NotScriptedReason = ""
    End Select
End Function

Private Function NoEquivalent(ByVal id As String) As String
    ' Recipes that are built (part, stock, setup, tools) but whose operation has no SOLIDWORKS CAM equivalent named by the recipe.
    If id = "M07a" Or id = "M07b" Then NoEquivalent = "3D Adaptive Clearing has no SOLIDWORKS CAM equivalent named by the recipe: the dome, stock, setup and tools are built, the operation is not (BY-HAND.md)"
End Function

Private Function Kind(ByVal id As String) As String
    Select Case id
        Case "M07a", "M07b": Kind = "dome"
        Case "M12a": Kind = "chamfer"
        Case "M13a": Kind = "wizard"
        Case Else: Kind = "plate"
    End Select
End Function

Private Function TopOffset(ByVal id As String) As Double
    If id = "M01b" Then TopOffset = 2 Else TopOffset = 1
End Function

Private Function OriginName(ByVal id As String) As String
    Select Case id
        Case "M01c": OriginName = "stock top face front-left corner"
        Case "M01d": OriginName = "stock top face back-right corner"
        Case "M01e": OriginName = "stock bottom face front-left corner"
        Case "M01f": OriginName = "stock top face front-right corner"
        Case Else: OriginName = "stock top face centre"
    End Select
End Function

Private Function OriginXyz(ByVal id As String) As String
    ' Part coordinates in mm; the plate sits at z 0..15 (dome 0..20) with the sketch plane on Front (XY), +Z up the extrusion.
    Dim top As Double
    top = TopOffset(id) + PartHeight(id)
    Select Case id
        Case "M01c": OriginXyz = "-32,-22," & Trim$(Str$(top))
        Case "M01d": OriginXyz = "32,22," & Trim$(Str$(top))
        Case "M01e": OriginXyz = "-32,-22,0"
        Case "M01f": OriginXyz = "32,-22," & Trim$(Str$(top))
        Case Else: OriginXyz = "0,0," & Trim$(Str$(top))
    End Select
End Function

Private Function PartHeight(ByVal id As String) As Double
    If Kind(id) = "dome" Then PartHeight = 20 Else PartHeight = 15
End Function

Private Function Setups(ByVal id As String) As Long
    If id = "M10a" Then Setups = 2 Else Setups = 1
End Function

Private Function Ops(ByVal id As String, ByVal setupNo As Long) As String
    ' "kind;tool;rpm;feed;detail" joined by "|". kind is our name; BY-HAND.md maps it to the SOLIDWORKS CAM operation.
    Select Case id
        Case "M02a": Ops = "face;1;10000;1000;stepover 4.5"
        Case "M02b": Ops = "face;1;10000;1000;stepover 3"
        Case "M04a": Ops = "pocket;1;10000;800;pocket floor loop, stepover 2.4, stepdown 2"
        Case "M04b": Ops = "pocket;1;10000;800;pocket floor loop, stepover 3, stepdown 2"
        Case "M05a": Ops = "contour;1;10000;1000;outer loop, 1 below bottom, stepdown 3"
        Case "M05b": Ops = "contour;1;10000;1000;outer loop, 1 below bottom, stepdown 3, tabs rectangular 5 x 2 every 50"
        Case "M06a": Ops = "drill;3;10000;200;four 6 mm holes, break-through 1, drilling - rapid out"
        Case "M06b": Ops = "drill;3;10000;200;four 6 mm holes, break-through 1, deep drilling - full retract, peck 3"
        Case "M10a"
            If setupNo = 1 Then Ops = "pocket;1;10000;800;pocket floor loop, stepover 2.4, stepdown 2" Else Ops = "face;1;10000;1000;stepover 4.5"
        Case "M11a", "M11b": Ops = "contour;1;10000;1000;outer loop, 1 below bottom, stepdown 3"
        Case "M12a": Ops = "chamfer;4;10000;600;1 x 45 degree top edges"
        Case "M13a": Ops = "drill;3;10000;200;four 6 mm Hole Wizard holes, found by Recognize Features"
        Case Else: Ops = ""
    End Select
End Function

Private Function HasTools(ByVal id As String) As Boolean
    HasTools = (Len(Ops(id, 1)) > 0 Or Len(NoEquivalent(id)) > 0 Or Len(PostName(id)) > 0)
End Function

Private Function OutName(ByVal id As String) As String
    OutName = "SW-" & id
End Function

Private Function PostName(ByVal id As String) As String
    If id = "M11a" Then PostName = "Fanuc"
    If id = "M11b" Then PostName = "Haas"
End Function

' ---------------------------------------------------------------- one recipe
Private Sub RunRecipe(ByVal id As String)
    Dim status As String, message As String, started As Double, files As String, fs As Object
    Dim reason As String
    On Error GoTo Failed
    currentId = id
    started = Timer
    stepJson = "": handSteps = "": failedStep = "": holeNote = "": readbackJson = "": files = "[]": geometryJson = "": geometryProblem = ""
    status = "failed"
    Set doc = Nothing
    reason = NotScriptedReason(id)
    If Len(reason) > 0 Then
        status = "not_scripted"
        message = reason
        GoTo Finished
    End If
    stepLabel = id & ": BuildPart"
    BuildPart id
    stepLabel = id & ": Cam"
    RunCam id
    If Len(failedStep) > 0 Then
        status = "failed"
        message = "CAM step " & failedStep & " failed (the part and STEP were still saved)"
    ElseIf Len(handSteps) > 0 Then
        status = "partly"
        message = "CAM steps not scripted (member not confirmed): " & handSteps & "; finish them with BY-HAND.md"
        If Len(NoEquivalent(id)) > 0 Then message = message & "; " & NoEquivalent(id)
    ElseIf Len(NoEquivalent(id)) > 0 Then
        status = "partly"
        message = NoEquivalent(id)
    Else
        status = "ok"
    End If
    stepLabel = id & ": GeometryCheck"
    GeometryCheck id
    If Len(geometryProblem) > 0 Then
        status = "failed"
        message = geometryProblem & IIf(Len(message) > 0, "; " & message, "")
    End If
    stepLabel = id & ": Save"
    SavePartAndStep id
    files = "[""" & OutName(id) & ".sldprt"",""" & OutName(id) & ".step""" & ExtraFiles(id) & "]"
    GoTo Finished
Failed:
    message = stepLabel & ": " & Err.Description
    AppendLog id, stepLabel, "failed " & CStr(Err.Number) & " " & Err.Description
    status = "failed"
    files = "[]"
    Resume Finished
Finished:
    On Error Resume Next
    If status = "failed" And Len(failedStep) > 0 Then
        files = "[""" & OutName(id) & ".sldprt"",""" & OutName(id) & ".step""" & ExtraFiles(id) & "]"
    ElseIf status = "failed" Then
        Set fs = CreateObject("Scripting.FileSystemObject")
        If fs.FileExists(runFolder & "\" & OutName(id) & ".sldprt") Then fs.DeleteFile runFolder & "\" & OutName(id) & ".sldprt"
        If fs.FileExists(runFolder & "\" & OutName(id) & ".step") Then fs.DeleteFile runFolder & "\" & OutName(id) & ".step"
    End If
    If Not doc Is Nothing Then app.CloseDoc doc.GetTitle()
    Set doc = Nothing
    Err.Clear
    PersistRow id, status, message, files, Timer - started
    AppendLog id, "recipe complete", status
End Sub

Private Function ExtraFiles(ByVal id As String) As String
    ' The tool library (<id>.tools) and a posted program (<id>__fanuc.nc) are listed only if the CAM steps really wrote them.
    Dim fs As Object, s As String, post As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    post = LCase$(PostName(id))
    If fs.FileExists(runFolder & "\" & OutName(id) & ".tools") Then s = s & ",""" & OutName(id) & ".tools"""
    If Len(post) > 0 Then
        If fs.FileExists(runFolder & "\" & OutName(id) & "__" & post & ".nc") Then s = s & ",""" & OutName(id) & "__" & post & ".nc"""
    End If
    ExtraFiles = s
End Function

Private Sub PersistRow(ByVal id As String, ByVal status As String, ByVal message As String, ByVal files As String, ByVal elapsed As Double)
    Dim row As String
    If elapsed < 0 Then elapsed = elapsed + 86400#
    row = "{""id"":" & Quote(OutName(id)) & ",""fusion_id"":" & Quote(id) & ",""status"":" & Quote(status) & ",""error"":" & Quote(message) & ",""files"":" & files & _
        ",""app"":""SolidWorks CAM"",""builder"":" & Quote(BUILDER_VERSION) & ",""solidworks_revision"":" & Quote(app.RevisionNumber()) & _
        ",""by_hand_steps"":" & Quote(handSteps) & ",""cam_steps"":[" & stepJson & "]"
    If status <> "not_scripted" Then row = row & ",""expected"":" & ExpectedJson(id) & ",""readback"":" & IIf(Len(readbackJson) > 0, readbackJson, "null")
    If Len(NoEquivalent(id)) > 0 Then row = row & ",""no_equivalent"":" & Quote(NoEquivalent(id))
    If Len(geometryJson) > 0 Then row = row & ",""geometry"":" & geometryJson
    If Len(holeNote) > 0 Then row = row & ",""hole_wizard"":" & Quote(holeNote)
    row = row & ",""seconds"":" & Replace(Format$(elapsed, "0.00"), ",", ".") & "}"
    If Len(resultRows) > 0 Then resultRows = resultRows & ","
    resultRows = resultRows & row
    WriteText runFolder & "\results.json", "[" & resultRows & "]"
End Sub

Private Function CountStatus(ByVal status As String) As Long
    Dim n As Long, p As Long, key As String
    key = """status"":""" & status & """"
    p = InStr(resultRows, key)
    Do While p > 0
        n = n + 1
        p = InStr(p + 1, resultRows, key)
    Loop
    CountStatus = n
End Function

' ---------------------------------------------------------------- the answer key (what a reader must extract)
Private Function ExpectedJson(ByVal id As String) As String
    Dim h As Double, top As Double, s As String, n As Long, k As Long, parts As Variant, f As Variant, o As String, setupNo As Long
    h = PartHeight(id)
    top = TopOffset(id)
    s = "{""part"":" & Quote(Kind(id)) & ",""part_bounds_mm"":{""x"":[-30,30],""y"":[-20,20],""z"":[0," & Trim$(Str$(h)) & "]}" & _
        ",""stock"":{""mode"":""bounding box with offsets"",""side_offset_mm"":2,""top_offset_mm"":" & Trim$(Str$(top)) & ",""bottom_offset_mm"":0" & _
        ",""size_mm"":[64,44," & Trim$(Str$(h + top)) & "]}" & _
        ",""machine"":""Mill"",""post"":" & Quote(PostName(id)) & ",""setups"":["
    For setupNo = 1 To Setups(id)
        If setupNo > 1 Then s = s & ","
        If setupNo = 2 Then
            s = s & "{""name"":""Setup2"",""origin_name"":""stock bottom face centre"",""origin_mm"":[0,0,0],""approach"":""-Z (tool comes from below, out of the bottom)"""
        Else
            s = s & "{""name"":""Setup1"",""origin_name"":" & Quote(OriginName(id)) & ",""origin_mm"":[" & OriginXyz(id) & "],""approach"":""+Z"""
        End If
        s = s & ",""operations"":["
        o = Ops(id, setupNo)
        If Len(o) > 0 Then
            parts = Split(o, "|")
            For k = 0 To UBound(parts)
                f = Split(parts(k), ";")
                If k > 0 Then s = s & ","
                s = s & "{""order"":" & CStr(k + 1) & ",""kind"":" & Quote(CStr(f(0))) & ",""tool"":" & CStr(f(1)) & ",""rpm"":" & CStr(f(2)) & ",""feed_mm_min"":" & CStr(f(3)) & ",""detail"":" & Quote(CStr(f(4))) & "}"
            Next k
        End If
        s = s & "]}"
    Next setupNo
    s = s & "],""tools"":" & IIf(HasTools(id), "[{""n"":1,""type"":""flat end mill"",""dia"":6,""flutes"":3},{""n"":2,""type"":""ball end mill"",""dia"":6,""flutes"":2},{""n"":3,""type"":""drill"",""dia"":6,""tip_deg"":118},{""n"":4,""type"":""chamfer mill"",""dia"":6,""tip_deg"":90}]", "[]") & _
        ",""toolpaths_saved_in_part"":" & IIf(Len(Ops(id, 1)) > 0, "true", "false") & "}"
    n = 0
    ExpectedJson = s
End Function

' ---------------------------------------------------------------- the part (regular SolidWorks API only)
Private Sub BuildPart(ByVal id As String)
    Dim template As String, why As String
    stepLabel = id & ": GetUserPreferenceStringValue"
    template = app.GetUserPreferenceStringValue(swDefaultTemplatePart)
    If Len(template) = 0 Then Err.Raise 5, , "No default part template is set (Tools > Options > Default Templates)"
    why = PersonalWhy(template)
    If Len(why) > 0 Then Err.Raise 5, , "The part template was refused because " & why & ". Pick a template in a neutral folder under Tools > Options > Default Templates. Nothing was built."
    stepLabel = id & ": NewDocument"
    Set doc = app.NewDocument(template, 0, 0#, 0#)
    If doc Is Nothing Then Err.Raise 5, , "NewDocument returned nothing"
    Select Case Kind(id)
        Case "dome": BuildDome
        Case Else: BuildPlate Kind(id)
    End Select
End Sub

Private Sub SelectFrontPlane()
    Dim f As Object
    stepLabel = currentId & ": SelectFrontPlane FirstFeature"
    Set f = doc.FirstFeature
    Do While Not f Is Nothing
        If f.GetTypeName2() = "RefPlane" Then
            stepLabel = currentId & ": SelectFrontPlane Select2"
            If Not f.Select2(False, 0) Then Err.Raise 5, , "Could not select the Front plane"
            Exit Sub
        End If
        Set f = f.GetNextFeature
    Loop
    Err.Raise 5, , "The part has no reference plane"
End Sub

Private Sub SelectTopFace(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    stepLabel = currentId & ": SelectTopFace SelectByRay"
    doc.ClearSelection2 True
    ' A ray down onto the top face at (x, y); Mark 0 as the Hole Wizard documentation asks.
    If Not doc.Extension.SelectByRay(x, y, z + 0.01, 0#, 0#, -1#, 0.0005, swSelFACES, False, 0, 0) Then Err.Raise 5, , "Top face not found at the ray"
End Sub

Private Sub BaseBlock(ByVal heightM As Double)
    Dim f As Object
    SelectFrontPlane
    stepLabel = currentId & ": BaseBlock InsertSketch"
    doc.SketchManager.InsertSketch True
    stepLabel = currentId & ": BaseBlock CreateCenterRectangle"
    doc.SketchManager.CreateCenterRectangle 0#, 0#, 0#, 0.03, 0.02, 0#
    doc.SketchManager.InsertSketch True
    stepLabel = currentId & ": BaseBlock FeatureExtrusion3"
    Set f = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, heightM, 0.01, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    If f Is Nothing Then Err.Raise 5, , "FeatureExtrusion3 returned no feature (base 60 x 40)"
End Sub

Private Sub BuildPlate(ByVal how As String)
    Dim f As Object
    BaseBlock 0.015
    ' The 30 x 20 pocket, corners R5, 5 deep: four lines and four quarter arcs on the top face.
    SelectTopFace 0.027, 0#, 0.015
    stepLabel = currentId & ": Pocket InsertSketch"
    doc.SketchManager.InsertSketch True
    stepLabel = currentId & ": Pocket CreateLine"
    doc.SketchManager.CreateLine -0.01, -0.01, 0#, 0.01, -0.01, 0#
    doc.SketchManager.CreateLine 0.015, -0.005, 0#, 0.015, 0.005, 0#
    doc.SketchManager.CreateLine 0.01, 0.01, 0#, -0.01, 0.01, 0#
    doc.SketchManager.CreateLine -0.015, 0.005, 0#, -0.015, -0.005, 0#
    stepLabel = currentId & ": Pocket CreateArc"
    doc.SketchManager.CreateArc 0.01, -0.005, 0#, 0.01, -0.01, 0#, 0.015, -0.005, 0#, 1
    doc.SketchManager.CreateArc 0.01, 0.005, 0#, 0.015, 0.005, 0#, 0.01, 0.01, 0#, 1
    doc.SketchManager.CreateArc -0.01, 0.005, 0#, -0.01, 0.01, 0#, -0.015, 0.005, 0#, 1
    doc.SketchManager.CreateArc -0.01, -0.005, 0#, -0.015, -0.005, 0#, -0.01, -0.01, 0#, 1
    doc.SketchManager.InsertSketch True
    stepLabel = currentId & ": Pocket FeatureCut4"
    Set f = doc.FeatureManager.FeatureCut4(True, False, False, swEndCondBlind, 0, 0.005, 0.01, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, False, False, False, 0, 0#, False, False)
    If f Is Nothing Then Err.Raise 5, , "FeatureCut4 returned no feature (pocket)"
    If how = "wizard" Then
        HoleWizardHoles
    Else
        CircleHoles
    End If
    If how = "chamfer" Then ChamferTop
End Sub

Private Sub CircleHoles()
    Dim f As Object
    SelectTopFace 0.027, 0#, 0.015
    stepLabel = currentId & ": Holes InsertSketch"
    doc.SketchManager.InsertSketch True
    stepLabel = currentId & ": Holes CreateCircleByRadius"
    doc.SketchManager.CreateCircleByRadius 0.022, 0.014, 0#, 0.003
    doc.SketchManager.CreateCircleByRadius -0.022, 0.014, 0#, 0.003
    doc.SketchManager.CreateCircleByRadius -0.022, -0.014, 0#, 0.003
    doc.SketchManager.CreateCircleByRadius 0.022, -0.014, 0#, 0.003
    doc.SketchManager.InsertSketch True
    stepLabel = currentId & ": Holes FeatureCut4"
    Set f = doc.FeatureManager.FeatureCut4(True, False, False, swEndCondThroughAll, 0, 0.01, 0.01, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, False, False, False, 0, 0#, False, False)
    If f Is Nothing Then Err.Raise 5, , "FeatureCut4 returned no feature (holes)"
End Sub

Private Sub HoleWizardHoles()
    ' M13a: the four holes as Hole Wizard holes (ISO, drill sizes, 6.0, through all). The enum values are on SolidWorks' pages
    ' (see API-COVERAGE.md); the size string "6.0" is NOT confirmed there, so a refusal falls back to plain cut holes and says so.
    Dim f As Object, xs As Variant, ys As Variant, i As Long
    On Error GoTo Plain
    xs = Array(0.022, -0.022, -0.022, 0.022)
    ys = Array(0.014, 0.014, -0.014, -0.014)
    doc.ClearSelection2 True
    stepLabel = currentId & ": HoleWizard SelectByRay"
    For i = 0 To 3
        If Not doc.Extension.SelectByRay(xs(i), ys(i), 0.025, 0#, 0#, -1#, 0.0005, swSelFACES, (i > 0), 0, 0) Then Err.Raise 5, , "face not found at hole " & CStr(i + 1)
    Next i
    stepLabel = currentId & ": HoleWizard5"
    Set f = doc.FeatureManager.HoleWizard5(swWzdHole, swStandardISO, swStandardISODrillSizes, "6.0", swEndCondThroughAll, 0.006, 0.015, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, "", False, True, True, True, True, False)
    If f Is Nothing Then Err.Raise 5, , "HoleWizard5 returned no feature"
    holeNote = "Hole Wizard feature made"
    Exit Sub
Plain:
    holeNote = "Hole Wizard refused (" & stepLabel & ": " & Err.Description & "); plain cut holes used, so Recognize Features finds them as ordinary holes"
    AppendLog currentId, "HoleWizard5", holeNote
    Err.Clear
    On Error GoTo 0
    doc.ClearSelection2 True
    CircleHoles
End Sub

Private Sub ChamferTop()
    Dim f As Object
    doc.ClearSelection2 True
    stepLabel = currentId & ": Chamfer SelectByID2"
    If Not doc.Extension.SelectByID2("", "EDGE", 0#, 0.02, 0.015, False, 0, Nothing, 0) Then Err.Raise 5, , "chamfer edge 1 not selected"
    If Not doc.Extension.SelectByID2("", "EDGE", 0#, -0.02, 0.015, True, 0, Nothing, 0) Then Err.Raise 5, , "chamfer edge 2 not selected"
    If Not doc.Extension.SelectByID2("", "EDGE", 0.03, 0#, 0.015, True, 0, Nothing, 0) Then Err.Raise 5, , "chamfer edge 3 not selected"
    If Not doc.Extension.SelectByID2("", "EDGE", -0.03, 0#, 0.015, True, 0, Nothing, 0) Then Err.Raise 5, , "chamfer edge 4 not selected"
    stepLabel = currentId & ": Chamfer InsertFeatureChamfer"
    Set f = doc.FeatureManager.InsertFeatureChamfer(0, swChamferAngleDistance, 0.001, PI_OVER_4, 0#, 0#, 0#, 0#)
    If f Is Nothing Then Err.Raise 5, , "InsertFeatureChamfer returned no feature"
End Sub

Private Sub BuildDome()
    Dim f As Object, i As Long, xs As Variant, ys As Variant
    BaseBlock 0.02
    xs = Array(0#, 0#, 0.03, -0.03)
    ys = Array(0.02, -0.02, 0#, 0#)
    doc.ClearSelection2 True
    stepLabel = currentId & ": Dome SelectByID2"
    For i = 0 To 3
        If Not doc.Extension.SelectByID2("", "EDGE", xs(i), ys(i), 0.02, (i > 0), 0, Nothing, 0) Then Err.Raise 5, , "top edge " & CStr(i + 1) & " not selected"
    Next i
    stepLabel = currentId & ": Dome FeatureFillet3"
    Set f = doc.FeatureManager.FeatureFillet3(swFeatureFilletUniformRadius Or swFeatureFilletPropagate, 0.01, 0#, 0#, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
    If f Is Nothing Then Err.Raise 5, , "FeatureFillet3 returned no feature (R10 top edges)"
End Sub

Private Function Num(ByVal value As Double, ByVal fmt As String) As String
    Num = Replace(Format$(value, fmt), ",", ".")
End Function

Private Sub GeometryCheck(ByVal id As String)
    ' The same check as expect.json for the M files: volume (plate 33500 - 665 pi = 31410.84 mm3, dome 44091.44 mm3) and bounding box.
    ' IModelDocExtension.CreateMassProperty gives metres cubed; IPartDoc.GetPartBox is approximate, so the box gets 0.05 mm of slack.
    Dim mp As Object, vol As Double, box As Variant, want As Double, hz As Double, bad As String, i As Long, lo As Variant, hi As Variant
    On Error GoTo Skipped
    Set mp = doc.Extension.CreateMassProperty()
    vol = mp.Volume * 1000000000#
    box = doc.GetPartBox(True)
    hz = PartHeight(id)
    lo = Array(-0.03, -0.02, 0#)
    hi = Array(0.03, 0.02, hz / 1000#)
    want = 0
    If Kind(id) = "dome" Then
        want = 44091.4446274
    ElseIf Kind(id) <> "chamfer" Then
        want = 31410.8408854
    End If
    If want > 0 Then
        If Abs(vol - want) > want * 0.001 Then bad = "volume " & Format$(vol, "0.00") & " mm3, expect.json says " & Format$(want, "0.00")
    End If
    For i = 0 To 2
        If Abs(box(i) - lo(i)) > 0.00005 Or Abs(box(i + 3) - hi(i)) > 0.00005 Then bad = bad & IIf(Len(bad) > 0, "; ", "") & "bounding box axis " & CStr(i) & " is off"
    Next i
    geometryJson = "{""volume_mm3"":" & Num(vol, "0.00") & ",""expect_volume_mm3"":" & IIf(want > 0, Num(want, "0.00"), "null") & ",""bbox_m"":[" & _
        Num(box(0), "0.0000") & "," & Num(box(1), "0.0000") & "," & Num(box(2), "0.0000") & "," & Num(box(3), "0.0000") & "," & Num(box(4), "0.0000") & "," & Num(box(5), "0.0000") & "]}"
    geometryProblem = bad
    Exit Sub
Skipped:
    geometryJson = "{""state"":" & Quote("not read: " & Err.Description) & "}"
    Err.Clear
End Sub

' ---------------------------------------------------------------- SOLIDWORKS CAM (every call through CamTry)
Private Sub RunCam(ByVal id As String)
    Dim setupNo As Long, o As Variant, k As Long, f As Variant, ops1 As String, toolNo As Long
    Dim h As Double, top As Double, org As Variant
    If Len(NotScriptedReason(id)) > 0 Then Exit Sub
    h = PartHeight(id)
    top = TopOffset(id)
    org = Split(OriginXyz(id), ",")
    CamTry "C02", "get the CAM part document", Array()
    CamTry "C03", "machine = Mill", Array("Mill")
    CamTry "C04", "stock = bounding box, side 2, top " & Trim$(Str$(top)) & ", bottom 0", Array(2#, 2#, top, 0#)
    If Len(PostName(id)) > 0 Then CamTry "C08", "post processor " & PostName(id), Array(PostName(id))
    If HasTools(id) Then
        CamTry "C07", "tool 1 flat end mill dia 6, 3 flutes", Array(1, "flat end mill", 6#, 3)
        CamTry "C07", "tool 2 ball end mill dia 6, 2 flutes", Array(2, "ball end mill", 6#, 2)
        CamTry "C07", "tool 3 drill dia 6, 118 deg", Array(3, "drill", 6#, 118#)
        If id = "M12a" Then CamTry "C07", "tool 4 chamfer mill dia 6, 90 deg", Array(4, "chamfer mill", 6#, 90#)
        CamTry "C13", "export the tool library as " & OutName(id) & ".tools", Array(runFolder & "\" & OutName(id) & ".tools")
    End If
    For setupNo = 1 To Setups(id)
        CamTry "C05", "new mill setup Setup" & CStr(setupNo), Array("Setup" & CStr(setupNo))
        If setupNo = 1 Then
            CamTry "C06", "setup origin " & OriginName(id) & " at " & OriginXyz(id) & ", approach +Z", Array(CDbl(org(0)), CDbl(org(1)), CDbl(org(2)), "+Z")
        Else
            CamTry "C06", "setup origin stock bottom face centre 0,0,0, approach -Z", Array(0#, 0#, 0#, "-Z")
        End If
        ops1 = Ops(id, setupNo)
        If Len(ops1) > 0 Then
            If id = "M06a" Or id = "M13a" Then CamTry "C09", "Recognize Features (holes)", Array("holes")
            If id = "M04a" Or id = "M10a" Or id = "M05a" Or id = "M11a" Or id = "M12a" Or id = "M02a" Or id = "M03a" Then CamTry "C09", "Recognize Features (pocket / perimeter)", Array("2.5axis")
            o = Split(ops1, "|")
            For k = 0 To UBound(o)
                f = Split(o(k), ";")
                CamTry "C10", "operation " & CStr(f(0)) & " with tool " & CStr(f(1)), Array(CStr(f(0)), CLng(f(1)))
                CamTry "C11", "feeds and speeds " & CStr(f(2)) & " rpm, " & CStr(f(3)) & " mm/min", Array(CLng(f(2)), CDbl(f(3)))
            Next k
            If id = "M05b" Then CamTry "C15", "tabs: rectangular, width 5, height 2, every 50 mm", Array(5#, 2#, 50#)
            If id = "M06b" Then CamTry "C16", "cycle: deep drilling - full retract, peck 3", Array("deep drilling - full retract", 3#)
            CamTry "C12", "generate toolpaths", Array()
        End If
    Next setupNo
    If Len(PostName(id)) > 0 Then CamTry "C14", "post process to " & OutName(id) & "__" & LCase$(PostName(id)) & ".nc (optional)", Array(runFolder & "\" & OutName(id) & "__" & LCase$(PostName(id)) & ".nc")
    CamReadback id
    toolNo = 0
End Sub

Private Sub CamTry(ByVal stepId As String, ByVal what As String, ByVal args As Variant)
    ' One CAM step. No member mapped -> logged, recorded by_hand, the run goes on. A mapped member that raises -> the recipe fails with
    ' the step named (failedStep) and the remaining CAM steps of that recipe are skipped; the run goes on with the next recipe.
    Dim path As String, parts As Variant, obj As Object, i As Long, kindOfCall As VbCallType, last As String
    If Len(failedStep) > 0 Then Exit Sub
    path = ""
    If Not memberMap Is Nothing Then
        If memberMap.Exists(stepId) Then path = memberMap(stepId)
    End If
    If Len(path) = 0 Or camRoot Is Nothing Then
        AppendLog currentId, "CAM " & stepId, what & ": by hand (no member confirmed in SolidWorks documentation; BY-HAND.md " & stepId & ")"
        NoteStep stepId, "by_hand", what
        Exit Sub
    End If
    AppendLog currentId, "CAM " & stepId, what & ": calling " & path
    On Error GoTo Failed
    stepLabel = currentId & ": CAM " & stepId & " " & what
    kindOfCall = VbMethod
    If Left$(path, 1) = "=" Then
        kindOfCall = VbLet
        path = Mid$(path, 2)
    End If
    parts = Split(path, ".")
    Set obj = camRoot
    For i = 0 To UBound(parts) - 1
        CamAssign CallByName(obj, CStr(parts(i)), VbGet)
        Set obj = camResult
    Next i
    last = CStr(parts(UBound(parts)))
    Select Case UBound(args)
        Case -1: CamAssign CallByName(obj, last, kindOfCall)
        Case 0: CamAssign CallByName(obj, last, kindOfCall, args(0))
        Case 1: CamAssign CallByName(obj, last, kindOfCall, args(0), args(1))
        Case 2: CamAssign CallByName(obj, last, kindOfCall, args(0), args(1), args(2))
        Case 3: CamAssign CallByName(obj, last, kindOfCall, args(0), args(1), args(2), args(3))
        Case Else: Err.Raise 5, , "too many arguments for " & stepId
    End Select
    NoteStep stepId, "ok", what
    Exit Sub
Failed:
    failedStep = stepId & " (" & what & ")"
    AppendLog currentId, "CAM " & stepId, "failed " & CStr(Err.Number) & " " & Err.Description
    NoteStep stepId, "failed", what & ": " & Err.Description
    Err.Clear
End Sub

Private Sub CamAssign(ByVal value As Variant)
    If IsObject(value) Then
        Set camResult = value
    Else
        camResult = value
    End If
End Sub

Private Sub NoteStep(ByVal stepId As String, ByVal state As String, ByVal what As String)
    If Len(stepJson) > 0 Then stepJson = stepJson & ","
    stepJson = stepJson & "{""step"":" & Quote(stepId) & ",""state"":" & Quote(state) & ",""what"":" & Quote(what) & "}"
    If state = "by_hand" Then
        If InStr("," & handSteps & ",", "," & stepId & ",") = 0 Then
            If Len(handSteps) > 0 Then handSteps = handSteps & ","
            handSteps = handSteps & stepId
        End If
    End If
End Sub

Private Sub CamReadback(ByVal id As String)
    ' Read-back steps R1..R3: stock size, setup origins, operation list. Only if mapped; otherwise the row says "unavailable".
    Dim path As String
    If memberMap Is Nothing Then Exit Sub
    If Len(failedStep) > 0 Then Exit Sub
    If Not (memberMap.Exists("R1") Or memberMap.Exists("R2") Or memberMap.Exists("R3")) Then
        readbackJson = "{""state"":""unavailable: no read-back member confirmed""}"
        Exit Sub
    End If
    On Error Resume Next
    readbackJson = "{""state"":""read"",""stock"":" & Quote(ReadbackOne("R1")) & ",""setups"":" & Quote(ReadbackOne("R2")) & ",""operations"":" & Quote(ReadbackOne("R3")) & "}"
    Err.Clear
End Sub

Private Function ReadbackOne(ByVal key As String) As String
    Dim parts As Variant, obj As Object, i As Long, text As String
    If Not memberMap.Exists(key) Or camRoot Is Nothing Then
        ReadbackOne = "unavailable"
        Exit Function
    End If
    On Error GoTo Bad
    parts = Split(CStr(memberMap(key)), ".")
    Set obj = camRoot
    For i = 0 To UBound(parts) - 1
        CamAssign CallByName(obj, CStr(parts(i)), VbGet)
        Set obj = camResult
    Next i
    CamAssign CallByName(obj, CStr(parts(UBound(parts))), VbGet)
    If IsObject(camResult) Then text = TypeName(camResult) Else text = CStr(camResult)
    ReadbackOne = text
    Exit Function
Bad:
    ReadbackOne = "error: " & Err.Description
    Err.Clear
End Function

' ---------------------------------------------------------------- save
Private Sub SavePartAndStep(ByVal id As String)
    Dim errors As Long, warnings As Long, ok As Boolean
    stepLabel = id & ": Save sldprt"
    ok = doc.Extension.SaveAs(runFolder & "\" & OutName(id) & ".sldprt", 0, 1, Nothing, errors, warnings)
    If Not ok Then Err.Raise 5, , "SaveAs .sldprt failed (errors " & CStr(errors) & ")"
    stepLabel = id & ": Save step"
    ok = doc.Extension.SaveAs(runFolder & "\" & OutName(id) & ".step", 0, 1, Nothing, errors, warnings)
    If Not ok Then Err.Raise 5, , "SaveAs .step failed (errors " & CStr(errors) & ")"
End Sub

' ---------------------------------------------------------------- log, json, files
Private Sub AppendLog(ByVal id As String, ByVal what As String, ByVal text As String)
    Dim channel As Integer
    channel = FreeFile
    Open runFolder & "\FixtureBuilder-CAM.log" For Append As #channel
    Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & Scrub(id) & " step=" & Scrub(what) & " " & Replace(Replace(Scrub(text), vbCr, "\r"), vbLf, "\n")
    Close #channel
End Sub

Private Sub WriteText(ByVal path As String, ByVal text As String)
    Dim channel As Integer
    channel = FreeFile
    Open path For Output As #channel
    Print #channel, Scrub(text);
    Close #channel
End Sub

Private Function Quote(ByVal text As String) As String
    Dim i As Long, ch As String, code As Long, out As String
    text = Scrub(text)
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        If ch = """" Then
            out = out & "\"""
        ElseIf ch = "\" Then
            out = out & "\\"
        ElseIf code < 32 Or code > 126 Then
            out = out & "\u" & Right$("0000" & Hex$(code), 4)
        Else
            out = out & ch
        End If
    Next i
    Quote = """" & out & """"
End Function

' ---------------------------------------------------------------- neutral folder, privacy
Private Function EnvText(ByVal variable As String) As String
    Dim value As String
    On Error Resume Next
    value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
    If value = "%" & variable & "%" Then value = ""
    If Err.Number <> 0 Then value = ""
    Err.Clear
    EnvText = Trim$(value)
End Function

Private Function DefaultRoot() As String
    Dim pub As String
    pub = Replace(EnvText("PUBLIC"), "/", "\")
    Do While Len(pub) > 0 And Right$(pub, 1) = "\"
        pub = Left$(pub, Len(pub) - 1)
    Loop
    If Len(pub) = 0 Then DefaultRoot = "C:\FixtureBuilder" Else DefaultRoot = pub & "\Documents\FixtureBuilder"
End Function

Private Sub EnsureFolder(ByVal fs As Object, ByVal path As String)
    If fs.FolderExists(path) Then Exit Sub
    If Len(fs.GetParentFolderName(path)) > 0 Then EnsureFolder fs, fs.GetParentFolderName(path)
    fs.CreateFolder path
End Sub

Private Function PersonalWhy(ByVal path As String) As String
    ' The first rule that applies, on the lower-cased path: not a full drive path; inside the user profile; a folder that is or
    ' contains the Windows user name; a OneDrive folder; a network share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, user As String, parts As Variant, i As Long, why As String
    p = LCase$(Replace(Trim$(path), "/", "\"))
    profile = LCase$(Replace(EnvText("USERPROFILE"), "/", "\"))
    user = LCase$(EnvText("USERNAME"))
    parts = Split(p, "\")
    If Not (Len(p) >= 3 And Mid$(p, 2, 1) = ":" And Mid$(p, 3, 1) = "\") And Left$(p, 2) <> "\\" Then why = "it is not a full path starting with a drive letter"
    If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share"
    If Len(why) = 0 And Len(profile) > 0 Then
        If p = profile Or Left$(p, Len(profile) + 1) = profile & "\" Then why = "it is inside your user profile folder"
    End If
    If Len(why) = 0 Then
        For i = 0 To UBound(parts)
            If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
            If Len(user) >= 3 And Len(parts(i)) > 0 Then
                If parts(i) = user Or InStr(parts(i), user) > 0 Then why = "a folder in its path contains your Windows user name"
            End If
        Next i
    End If
    If Len(why) = 0 Then
        For i = 0 To UBound(parts) - 1
            If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" Then why = "it is inside the personal folder of a Windows user"
        Next i
    End If
    PersonalWhy = why
End Function

Private Function PersonalReason(ByVal path As String) As String
    Dim why As String
    why = PersonalWhy(path)
    If Len(why) = 0 Then Exit Function
    PersonalReason = "The output folder was refused because " & why & ". SolidWorks stores paths and the user name inside the files it saves, so the files you send would show them. " & _
        "Use a neutral folder instead, for example " & DefaultRoot() & ". Nothing was built."
End Function

Private Function Scrub(ByVal text As String) As String
    ' Replaces the profile path and the Windows user name (3+ characters) in any text we write or show.
    Dim profile As String, user As String
    profile = EnvText("USERPROFILE")
    user = EnvText("USERNAME")
    If Len(profile) > 3 Then text = Replace(text, profile, "<user-profile>", 1, -1, vbTextCompare)
    If Len(user) >= 3 Then text = Replace(text, user, "<user>", 1, -1, vbTextCompare)
    Scrub = text
End Function

Private Sub ScrubFolder(ByVal fs As Object, ByVal folder As String)
    ' Every text file in the folder (STEP, json, log, ini) is rewritten without the user name. The .sldprt files cannot be scrubbed.
    Dim file As Object, ext As String, ts As Object, text As String, clean As String
    On Error Resume Next
    For Each file In fs.GetFolder(folder).Files
        ext = LCase$(fs.GetExtensionName(file.Name))
        If ext = "step" Or ext = "stp" Or ext = "json" Or ext = "log" Or ext = "ini" Or ext = "nc" Or ext = "txt" Then
            Set ts = fs.OpenTextFile(file.Path, 1)
            text = ts.ReadAll
            ts.Close
            clean = Scrub(text)
            If clean <> text Then
                Set ts = fs.OpenTextFile(file.Path, 2)
                ts.Write clean
                ts.Close
            End If
        End If
    Next file
    Err.Clear
End Sub

' ---------------------------------------------------------------- zip, finish message
Private Function MakeZip(ByVal folder As String) As Boolean
    ' The zip is written by this macro itself (stored entries, no compression): no PowerShell, no shell, no other program.
    Dim path As String, channel As Integer
    path = folder & "-zip-error.txt"
    On Error GoTo Failed
    stepLabel = "MakeZip write"
    MakeZip = WriteZip(folder, folder & ".zip")
    Exit Function
Failed:
    AppendLog "setup", "zip", "failed " & Err.Description
    On Error Resume Next
    channel = FreeFile
    Open path For Output As #channel
    Print #channel, Scrub(stepLabel & ": " & Err.Description)
    Close #channel
    MakeZip = False
End Function

' Test entry (outside SolidWorks): zip one folder with the same code.
Public Function ZipSelfTest(ByVal folder As String, ByVal targetZip As String) As Boolean
    ZipSelfTest = WriteZip(folder, targetZip)
End Function

' Zip signatures in decimal: 67324752 = PK\3\4 local header, 33639248 = PK\1\2 central entry, 101010256 = PK\5\6 end record.
' CRC-32 polynomial -306674912 = EDB88320 hex.
Private Function WriteZip(ByVal folder As String, ByVal targetZip As String) As Boolean
    Dim fs As Object, file As Object, zf As Integer, src As Integer, data() As Byte, nameBytes() As Byte
    Dim names() As String, crcs() As Long, sizes() As Long, offsets() As Long, times() As Integer, dates() As Integer
    Dim n As Long, i As Long, size As Long, crc As Long, cdStart As Long, cdSize As Long, leaf As String, stamp As Date
    Set fs = CreateObject("Scripting.FileSystemObject")
    leaf = fs.GetFileName(folder)
    If fs.FileExists(targetZip) Then fs.DeleteFile targetZip, True
    n = fs.GetFolder(folder).Files.Count
    If n = 0 Then Exit Function
    ReDim names(0 To n - 1): ReDim crcs(0 To n - 1): ReDim sizes(0 To n - 1): ReDim offsets(0 To n - 1)
    ReDim times(0 To n - 1): ReDim dates(0 To n - 1)
    zf = FreeFile
    Open targetZip For Binary Access Write As #zf
    i = 0
    For Each file In fs.GetFolder(folder).Files
        names(i) = leaf & "/" & file.Name
        size = file.Size
        src = FreeFile
        Open file.Path For Binary Access Read As #src
        If size > 0 Then
            ReDim data(0 To size - 1)
            Get #src, 1, data
        End If
        Close #src
        crc = Crc32(data, size)
        stamp = file.DateLastModified
        times(i) = DosTime(stamp): dates(i) = DosDate(stamp)
        crcs(i) = crc: sizes(i) = size
        offsets(i) = Seek(zf) - 1
        nameBytes = StrConv(names(i), vbFromUnicode)
        PutL zf, 67324752
        PutI zf, 20: PutI zf, 0: PutI zf, 0
        PutI zf, times(i): PutI zf, dates(i)
        PutL zf, crc: PutL zf, size: PutL zf, size
        PutI zf, UBound(nameBytes) + 1: PutI zf, 0
        Put #zf, , nameBytes
        If size > 0 Then Put #zf, , data
        Erase data
        i = i + 1
        If i >= n Then Exit For
    Next file
    n = i
    cdStart = Seek(zf) - 1
    For i = 0 To n - 1
        nameBytes = StrConv(names(i), vbFromUnicode)
        PutL zf, 33639248
        PutI zf, 20: PutI zf, 20: PutI zf, 0: PutI zf, 0
        PutI zf, times(i): PutI zf, dates(i)
        PutL zf, crcs(i): PutL zf, sizes(i): PutL zf, sizes(i)
        PutI zf, UBound(nameBytes) + 1: PutI zf, 0: PutI zf, 0
        PutI zf, 0: PutI zf, 0: PutL zf, 0
        PutL zf, offsets(i)
        Put #zf, , nameBytes
    Next i
    cdSize = Seek(zf) - 1 - cdStart
    PutL zf, 101010256
    PutI zf, 0: PutI zf, 0: PutI zf, n: PutI zf, n
    PutL zf, cdSize: PutL zf, cdStart: PutI zf, 0
    Close #zf
    WriteZip = fs.FileExists(targetZip)
End Function

Private Sub PutL(ByVal channel As Integer, ByVal value As Long)
    Put #channel, , value
End Sub

Private Sub PutI(ByVal channel As Integer, ByVal value As Long)
    Dim v As Integer
    If value > 32767 Then value = value - 65536
    v = CInt(value)
    Put #channel, , v
End Sub

Private Function Crc32(ByRef data() As Byte, ByVal size As Long) As Long
    Static table(0 To 255) As Long, ready As Boolean
    Dim i As Long, j As Long, c As Long
    If Not ready Then
        For i = 0 To 255
            c = i
            For j = 0 To 7
                If (c And 1) <> 0 Then
                    c = (((c And -2) \ 2) And 2147483647) Xor -306674912
                Else
                    c = ((c And -2) \ 2) And 2147483647
                End If
            Next j
            table(i) = c
        Next i
        ready = True
    End If
    c = -1
    For i = 0 To size - 1
        c = table((c Xor data(i)) And 255) Xor (((c And -256) \ 256) And 16777215)
    Next i
    Crc32 = Not c
End Function

Private Function DosTime(ByVal d As Date) As Integer
    Dim v As Long
    v = Hour(d) * 2048& + Minute(d) * 32& + Second(d) \ 2
    If v > 32767 Then v = v - 65536
    DosTime = CInt(v)
End Function

Private Function DosDate(ByVal d As Date) As Integer
    Dim v As Long
    v = (Year(d) - 1980) * 512& + Month(d) * 32& + Day(d)
    If v > 32767 Then v = v - 65536
    DosDate = CInt(v)
End Function

' The parts are built and zipped in the neutral output folder (SolidWorks stamps the save path, so never under the user's folder);
' only the finished zip is copied to the Desktop as Windows resolves it, so it is easy to find and attach.
Private Function DesktopCopy(ByVal zipFile As String) As String
    Dim fs As Object, desk As String
    DesktopCopy = zipFile
    Set fs = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    desk = CreateObject("WScript.Shell").SpecialFolders("Desktop")
    If Len(desk) = 0 Then desk = CreateObject("Shell.Application").Namespace(0).Self.Path
    If Len(desk) = 0 Then Exit Function
    If Not fs.FolderExists(desk) Then Exit Function
    Err.Clear
    fs.CopyFile zipFile, fs.BuildPath(desk, fs.GetFileName(zipFile)), True
    If Err.Number = 0 And fs.FileExists(fs.BuildPath(desk, fs.GetFileName(zipFile))) Then
        DesktopCopy = fs.BuildPath(desk, fs.GetFileName(zipFile))
        AppendLog "setup", "zip", "copied to the Desktop"
    Else
        AppendLog "setup", "zip", "the Desktop could not be written; the zip stays in the output folder"
    End If
    Err.Clear
End Function

Private Function FinishMessage(ByVal folder As String, ByVal zipMade As Boolean) As String
    Dim total As Long, counts As String
    total = CountStatus("ok") + CountStatus("partly") + CountStatus("failed") + CountStatus("not_scripted")
    counts = CStr(total) & " recipes: " & CStr(CountStatus("ok")) & " built with CAM, " & CStr(CountStatus("partly")) & " built, CAM steps still to do by hand (BY-HAND.md), " & _
        CStr(CountStatus("failed")) & " failed, " & CStr(CountStatus("not_scripted")) & " not scripted (details in FixtureBuilder-CAM.log)."
    If CountStatus("partly") > 0 Then counts = counts & vbLf & "Open each partly file in the folder, follow BY-HAND.md for its recipe id, save it (Ctrl+S) and make the STEP again before you zip it."
    If zipMade Then
        FinishMessage = counts & vbLf & "Succeeded. Attach this file in the DM:" & vbLf & vbLf & sendPath
    Else
        FinishMessage = counts & vbLf & "The zip could not be made (see " & folder & "-zip-error.txt)." & vbLf & "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and send that zip:" & vbLf & folder
    End If
End Function
