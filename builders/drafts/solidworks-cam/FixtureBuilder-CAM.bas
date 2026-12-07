Attribute VB_Name = "FixtureBuilderCAM"
Option Explicit
' DRAFT, not published. SolidWorks 2026 + SOLIDWORKS CAM. Tools > Macro > New, import this .bas, run main.
' Builds each CAM fixture part with the regular SolidWorks API, drives SOLIDWORKS CAM through its own API, saves
' <id>.sldprt + <id>.step, writes results.json + FixtureBuilder-CAM.log, zips the folder and says which file to send.
'
' CLEAN ROOM (read API-COVERAGE.md first): every CAM member called here is in the type-library listing of
' SOLIDWORKS CAM 2026 (cwapiu.dll, library CAMWORKSLib 25.0, and the add-in library cwaddinu.dll) that CamApiProbe took on
' a volunteer's install. Members are named "Interface.Member" in the Called lines, so the log says what ran. Where the
' listing does not settle what a value means, the candidates are tried in order and the one that the read-back confirms
' is logged; a step that no candidate satisfies fails that recipe with the step named, never with a dialog.
' The file the volunteer attaches: the zip in the output folder (C:\Users\Public\Documents\FixtureBuilder by default); a Desktop copy only when COPY_ZIP_TO_DESKTOP is True.
' Per-recipe time budget (owner: 2 minutes). VBA is single-threaded, so a call that hangs inside SolidWorks cannot be cut
' short; the clock is checked before every CAM step, and a recipe over budget stops there, is logged and the run goes on.
Private Const RECIPE_BUDGET_S As Double = 120
' True: operations come only from the whole-part operation plan (see InsertOp).
Private Const NO_SINGLE_INSERTS As Boolean = True
Private recipeStart As Double
Private overBudget As String
' The part template, found once per run (PartTemplate).
Private foundTemplate As String
Private sendPath As String
Private Const BUILDER_VERSION As String = "2026.12.02.21-cam-draft"
' Output parent folder; empty uses Public\Documents\FixtureBuilder (C:\Users\Public\Documents\FixtureBuilder).
Private Const OUTPUT_FOLDER As String = ""
' True also copies the finished zip to the Desktop. Off by default, so nothing lands on the volunteer's Desktop.
Private Const COPY_ZIP_TO_DESKTOP As Boolean = False
' coclass MWAddin (cwaddinu.dll, CAMWORKSADDINLib) and coclass CWApp (cwapiu.dll, CAMWORKSLib), from the listing.
Private Const CAM_ADDIN_CLSID As String = "{CCAC6208-0E19-6455-2022-2026CEB541FA}"
Private Const CAM_APP_CLSID As String = "{6015E885-0B0D-11D6-2012-2018CE99E55F}"
' ProgIDs are not in the listing; these follow the ATL rule <project>.<coclass> with the project read from the
' library names (CAMWORKSADDINLib, CAMWORKSLib). They are only the last candidates and the log says when one was used.
Private Const CAM_ADDIN_PROGID As String = "CAMWorksAddin.MWAddin"
Private Const CAM_APP_PROGID As String = "CAMWorks.CWApp"
Private Const swDefaultTemplatePart As Long = 8
Private Const swFileLocationsDocumentTemplates As Long = 6
Private Const swSelFACES As Long = 2
Private Const swEndCondBlind As Long = 0
Private Const swEndCondThroughAll As Long = 1
Private Const swChamferAngleDistance As Long = 1
Private Const swInputDimValOnCreate As Long = 10
Private Const swShowErrorsEveryRebuild As Long = 77
Private Const swWarnSaveUpdateErrors As Long = 329
Private Const swRebuildErrorAction As Long = 306
Private Const swContinueResponse_Stop As Long = 1
Private Const swStepAP As Long = 78
Private Const swFeatureFilletUniformRadius As Long = 2
Private Const swFeatureFilletPropagate As Long = 1
Private Const swWzdHole As Long = 2
Private Const swStandardISO As Long = 8
Private Const swStandardISODrillSizes As Long = 143
Private Const PI_OVER_4 As Double = 0.785398163397448
' SOLIDWORKS CAM enum values, each with the enum it comes from in the listing.
Private Const CW_DOCUMENT_PART As Long = 1               ' CWDocumentTypes_e
Private Const CW_MACHINE_TYPE_MILL As Long = 1           ' CWMachineType
Private Const CW_MM As Long = 0                          ' CWLengthUnits_e
Private Const CW_GOP_REGENERATE As Long = 2              ' CWGOPPreference_e
Private Const CW_EMF_FEAT_TYPE_HOLES As Long = 0         ' CWEMFFeatType
Private Const CW_EMF_FEAT_TYPE_NON_HOLES As Long = 1
Private Const CW_EMF_FEAT_TYPE_PART_PERIMETER As Long = 3
Private Const CW_EMF_FEAT_TYPE_FACE As Long = 5
Private Const CW_PERIMETER_FEATURE_BOSS_TYPE As Long = 0 ' CWPerimeterFeatureType_e
Private Const CW_OPSETUP_ORIGIN_WORKPIECE_CORNER As Long = 4 ' CWOpSetupOriginType_e
Private Const CW_OPSETUP_ORIGIN_TOP_CENTRE As Long = 6
Private Const CW_OPSETUP_ORIGIN_BOTTOM_CENTRE As Long = 7
Private Const CW_WP_VERTEX_TOP_TOPLEFT As Long = 0       ' CW_WORKPIECE_VERTEX_e
Private Const CW_WP_VERTEX_TOP_TOPRIGHT As Long = 1
Private Const CW_WP_VERTEX_TOP_BOTTOMRIGHT As Long = 2
Private Const CW_WP_VERTEX_TOP_BOTTOMLEFT As Long = 3
Private Const CW_WP_VERTEX_BOT_TOPLEFT As Long = 4
Private Const CW_WP_VERTEX_BOT_BOTTOMLEFT As Long = 7
Private Const CW_WP_VERTEX_TOP_CENTER As Long = 8
Private Const CW_WP_VERTEX_BOTTOM_CENTER As Long = 9
Private Const CW_TOOL_MILL As Long = 1                   ' CWToolType_e
Private Const CW_TOOL_DRILL As Long = 2
Private Const CW_TOOL_COUNTERSINK As Long = 9
Private Const CW_DB_TOOL_TYPE_DRILL As Long = 2          ' CWDBToolType_e
Private Const CW_DB_TOOL_TYPE_FLAT_MILL As Long = 3
Private Const CW_DB_TOOL_TYPE_BALL_MILL As Long = 4
Private Const CW_DB_TOOL_TYPE_COUNTER_SINK As Long = 14
Private Const CW_FLAT_END_MILLS As Long = 1              ' CWMillToolType
Private Const CW_BALL_END_MILLS As Long = 2
Private Const CW_FEED_SPEED_BY_OPERATION As Long = 0     ' CWFeedSpeedMethod
Private Const CW_DRILL_TYPE_DRILLING As Long = 0         ' CWDrillType_e
Private Const CW_DRILL_TYPE_PECKING As Long = 1
Private Const CW_ADAPTIVE_ROUGHING As Long = 9           ' CWPocketMethod_e
Private Const CW_ROUGH_PATTERN_ADAPTIVE As Long = 3      ' CW_RoughPatternMethod_e (CW_RoughPatternMethod_ADAPTIVE)
Private Const PATTERNPROJECTTYPE_SLICE As Long = 0       ' CWPatternType_e
Private Const PATTERNXYSTEPOVERMETHOD_DISTANCE As Long = 0 ' CWPatternXYStepOverMethod_e
Private Const PASSMETHOD_3DSTEPOVER As Long = 0          ' CWPassMethod_e
Private Const CW_VISISTEPOVERMETHOD_CONSTANT As Long = 0 ' CW_VISIStepOverMethod_e
Private Const MSG_IDOK As Long = 1                       ' the Windows message-box answer OK, for ICWEventGenerator.SetResponse
Private Const CW_OP_DRILL As Long = 0                    ' CWOperationTypes_e
Private Const CW_OP_ROUGH_MILL As Long = 8
Private Const CW_OP_CONTOUR_MILL As Long = 9
Private Const CWOPER_ROUGH_MILL As Long = 0              ' CWOperationsCatalog
' A check made by this macro (not an error SolidWorks or CAM raised): vbObjectError + 513, logged as HRESULT 0x80040201.
Private Const CHECK_ERR As Long = -2147220991
' HRESULTs in decimal: E_POINTER 0x80004003, E_NOINTERFACE 0x80004002, E_INVALIDARG 0x80070057; a VBA error n is 0x800A0000 + n.
Private Const E_POINTER As Long = -2147467261
Private Const E_NOINTERFACE As Long = -2147467262
Private Const E_INVALIDARG As Long = -2147024809
Private Const VBA_HRESULT_BASE As Long = -2146828288
' The SolidWorks API is in metres. The SOLIDWORKS CAM API takes and returns lengths in the CAM document's units when
' ICWApp5.UseDocumentUnit is True (set in CamQuiet, put back at the end) and the units are mm (ICWDoc3.SetDocUnits CW_MM);
' C04 measures what one CAM length unit is from the stock read-back (60 mm part + 2 x side offset), and every length and feed
' the macro gives CAM goes through Cu(mm) with that scale: CAM units per mm (1 = mm, 0.0393701 = inch, 0.001 = metre).
Private bboxScale As Double
' The recipe's operations came from SOLIDWORKS CAM's own plan (CamPlanFallback), and its toolpaths were generated.
Private planUsed As Boolean
Private toolpathsOk As Boolean
Private camScale As Double
Private unitOld As Boolean
Private unitSet As Boolean
' The interfaces Q could not reach in the current step ("ICWDoc3 0x80004002"), written into the failure line.
Private qMisses As String
' A failure in a step whose later steps can still run (an origin, the post, a feed, an operation parameter): the recipe
' is failed at the end, but the remaining CAM steps still run, so one field run shows every step.
Private softFailed As String

#If Win64 Then
Private Const PTR_SIZE As Long = 8
#Else
Private Const PTR_SIZE As Long = 4
#End If
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32.dll" (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByRef prgvt As Integer, ByRef prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long
Private Declare PtrSafe Function IIDFromString Lib "ole32.dll" (ByVal lpsz As LongPtr, ByRef lpiid As Any) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As LongPtr)
Private Declare PtrSafe Function CreateStdDispatch Lib "oleaut32.dll" (ByVal punkOuter As LongPtr, ByVal pvThis As LongPtr, ByVal ptinfo As LongPtr, ByRef ppunkStdDisp As LongPtr) As Long
Private Declare PtrSafe Function LoadRegTypeLib Lib "oleaut32.dll" (ByRef rguid As Any, ByVal wVerMajor As Integer, ByVal wVerMinor As Integer, ByVal lcid As Long, ByRef pptlib As LongPtr) As Long

Private sketchXf As Object
Private sketchAddToDB As Boolean
' Interface views (see StdView): the CAM type library, and per recipe the wrapped views with the pointers they hold.
Private camTlb As LongPtr
Private qCache As Object
Private qHeld As Collection
' SolidWorks settings the run changes (as the main builder does) and puts back at the end.
Private prefsSaved As Boolean
Private oldInputDim As Boolean
Private oldShowErrors As Boolean
Private oldWarnSave As Boolean
Private oldRebuildAction As Long
Private oldStepAP As Long
' Crash guard (field run 2026-12-01: SolidWorks crashed inside ICWOpSetup3.InsertOperation). A risky CAM call writes
' cam-crash-marker.txt in the output root first and deletes it after; a marker left behind means that call crashed
' SolidWorks, so it is added to cam-crash-skips.txt and every later run skips it.
Private crashRoot As String
Private crashSkips As Object
Private app As Object
Private doc As Object
Private currentId As String
Private stepLabel As String
Private runFolder As String
Private resultRows As String
Private holeNote As String
Private geometryJson As String
Private geometryProblem As String
Private readbackJson As String
' SOLIDWORKS CAM objects (late-bound), the route that gave the application, and the settings put back at the end.
Private cwAddin As Object
Private cwApp As Object
Private camRoute As String
Private silentOld As Boolean
Private silentSet As Boolean
Private progressOld As Boolean
Private progressSet As Boolean
Private cwDoc As Object
Private cwMach As Object
Private cwCrib As Object
Private cwSetup(1 To 2) As Object
Private cwOpSetup(1 To 2) As Object
Private cwTool(1 To 4) As Object
Private opObjs As Collection
Private opSpecs As Collection
' The CAM step that runs now, the members it called, and what the recipe row records.
Private curStep As String
Private curWhat As String
Private curMembers As String
Private curMember As String
Private curNote As String
Private stepJson As String
Private failedStep As String
Private rowNotes As String
Private axisOne As Variant

Public Sub main()
    Dim target As String, fs As Object, folder As String, attempt As Long, root As String
    Dim ids As Variant, i As Long, finalMessage As String, finishText As String, zipMade As Boolean
    Dim camNote As String, errNo As Long, errDesc As String
    On Error GoTo Fatal
    currentId = "setup"
    ' Module state from an earlier run in the same SolidWorks session is not carried over.
    runFolder = "": sendPath = "": overBudget = "": camScale = 1: bboxScale = 1
    target = OUTPUT_FOLDER
    If Len(target) = 0 Then target = DefaultRoot()
    finalMessage = PersonalReason(target)
    If Len(finalMessage) > 0 Then GoTo Cleanup
    crashRoot = target
    stepLabel = "main SldWorks"
    Set app = CallByName(Application, "SldWorks", VbGet)
    Set fs = CreateObject("Scripting.FileSystemObject")
    EnsureFolder fs, target
    ' First of all: is SOLIDWORKS CAM on, and can the macro reach its application object? Nothing is built if not.
    stepLabel = "main CamConnect"
    camNote = CamConnect()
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
    AppendLog "setup", "CAM C01", camNote
    LoadCrashSkips
    stepLabel = "main CamQuiet"
    CamQuiet True
    SolidWorksQuiet True
    ids = Split(RecipeList(), ",")
    ' The part template is found once, before any recipe: without one nothing can be built, so the run stops with the reason.
    stepLabel = "main PartTemplate"
    foundTemplate = PartTemplate()
    ' One self-test on a throw-away plate: every CAM interface and member the recipes use, logged as a preflight block.
    stepLabel = "main PreflightCam"
    PreflightCam
    For i = 0 To UBound(ids)
        RunRecipe CStr(ids(i))
    Next i
    AppendLog "setup", "summary", "ok=" & CStr(CountStatus("ok")) & " ok-cam-plan=" & CStr(CountStatus("ok-cam-plan")) & " failed=" & CStr(CountStatus("failed")) & " not_scripted=" & CStr(CountStatus("not_scripted"))
    AppendLog "setup", "summary info", "SolidWorks stamps the saving user's name in each .sldprt; the STEP files and text files are scrubbed of the user name, the .sldprt files cannot be."
    CamQuiet False
    SolidWorksQuiet False
    stepLabel = "main Sweep"
    ScrubFolder fs, folder
    zipMade = MakeZip(folder)
    sendPath = folder & ".zip"
    If zipMade Then sendPath = DesktopCopy(sendPath)
    finishText = FinishMessage(folder, zipMade)
    AppendLog "setup", "finish", finishText
    GoTo Cleanup
Fatal:
    ' Err is read before any other statement: On Error Resume Next would clear it.
    errNo = Err.Number
    errDesc = Err.Description
    finalMessage = stepLabel & ": " & errDesc
    If Left$(errDesc, 32) = "SolidWorks has no part template " Then finalMessage = errDesc
    Resume Cleanup
Cleanup:
    On Error Resume Next
    ReleaseCam
    CloseRecipeDoc
    CamQuiet False
    SolidWorksQuiet False
    Err.Clear
    If Len(finalMessage) > 0 And Len(runFolder) > 0 Then
        ' A stop after the folder was made: the log and results so far are still zipped, so the run is not lost.
        AppendLog currentId, stepLabel, "fatal: " & ErrText(errNo, errDesc)
        ScrubFolder fs, runFolder
        If MakeZip(runFolder) Then
            sendPath = DesktopCopy(runFolder & ".zip")
            finalMessage = finalMessage & vbLf & vbLf & "Attach this file in the DM:" & vbLf & sendPath
        End If
        Err.Clear
    End If
    If Len(finalMessage) > 0 Then
        If Not IsUnattended() Then
            If Len(sendPath) > 0 Then
                MsgBox Replace(Scrub(finalMessage), Scrub(sendPath), sendPath), vbExclamation, "SolidWorks CAM fixtures"
            Else
                MsgBox Scrub(finalMessage), vbExclamation, "SolidWorks CAM fixtures"
            End If
        End If
    ElseIf Len(finishText) > 0 And Not IsUnattended() Then
        If zipMade Then CreateObject("WScript.Shell").Run "explorer.exe /select,""" & sendPath & """", 1, False
        ' The box shows the real path of the file to attach (only this computer sees it); the rest of the text stays scrubbed.
        MsgBox Replace(Scrub(finishText), Scrub(sendPath), sendPath), vbInformation, "SolidWorks CAM fixtures"
    End If
End Sub

Private Function IsUnattended() As Boolean
    IsUnattended = (Trim$(Environ$("FIXTURE_UNATTENDED")) = "1")
End Function

' ---------------------------------------------------------------- C01: the add-in and the CAM application (first thing main does)
Private Function CamConnect() As String
    ' Returns "STOP <text>" (nothing is built) or the log note naming the route that gave the CWApp object.
    ' 1. The add-in must be loaded: ISldWorks.GetAddInObject with the MWAddin CLSID, then its ProgID; if neither answers,
    '    ISldWorks.LoadAddIn with the add-in DLL that Windows registers for that CLSID (this session only), then ask again.
    ' 2. The CWApp object: IMWAddin.GetCWApp, else GetObject("new:{CWApp}") (in-process with SolidWorks), else CreateObject.
    Dim how As String, dll As String, rc As Long, note As String, ver As String
    how = "SOLIDWORKS CAM is not on, so nothing was built. Turn it on: in SolidWorks choose Tools > Add-Ins, tick SOLIDWORKS CAM " & _
        "(the left box loads it now, the right box loads it at every start), click OK, and wait for the CAM tab (CAMManager) to appear. " & _
        "SOLIDWORKS CAM needs a SolidWorks licence that includes CAM. Then run this macro again."
    On Error Resume Next
    Set cwAddin = app.GetAddInObject(CAM_ADDIN_CLSID)
    If Not cwAddin Is Nothing Then note = "add-in: ISldWorks.GetAddInObject(" & CAM_ADDIN_CLSID & ")"
    Err.Clear
    If cwAddin Is Nothing Then
        Set cwAddin = app.GetAddInObject(CAM_ADDIN_PROGID)
        If Not cwAddin Is Nothing Then note = "add-in: ISldWorks.GetAddInObject(" & CAM_ADDIN_PROGID & ")"
        Err.Clear
    End If
    If cwAddin Is Nothing Then
        dll = CreateObject("WScript.Shell").RegRead("HKEY_CLASSES_ROOT\CLSID\" & CAM_ADDIN_CLSID & "\InprocServer32\")
        Err.Clear
        If Len(dll) > 0 Then
            rc = app.LoadAddIn(dll)
            Err.Clear
            Set cwAddin = app.GetAddInObject(CAM_ADDIN_CLSID)
            Err.Clear
            If Not cwAddin Is Nothing Then note = "add-in: was off; ISldWorks.LoadAddIn returned " & CStr(rc) & ", then ISldWorks.GetAddInObject answered"
        End If
    End If
    If cwAddin Is Nothing Then
        CamConnect = "STOP " & how
        Exit Function
    End If
    Set cwApp = cwAddin.GetCWApp()
    If Not cwApp Is Nothing Then note = note & "; CWApp: IMWAddin.GetCWApp"
    Err.Clear
    If cwApp Is Nothing Then
        Set cwApp = GetObject("new:" & CAM_APP_CLSID)
        If Not cwApp Is Nothing Then note = note & "; CWApp: GetObject(new:" & CAM_APP_CLSID & ") after IMWAddin.GetCWApp gave nothing"
        Err.Clear
    End If
    If cwApp Is Nothing Then
        Set cwApp = CreateObject(CAM_APP_PROGID)
        If Not cwApp Is Nothing Then note = note & "; CWApp: CreateObject(" & CAM_APP_PROGID & "), the inferred ProgID"
        Err.Clear
    End If
    If cwApp Is Nothing Then
        CamConnect = "STOP The SOLIDWORKS CAM add-in is loaded but its application object did not answer (IMWAddin.GetCWApp, " & _
            "GetObject new:" & CAM_APP_CLSID & " and CreateObject " & CAM_APP_PROGID & " all gave nothing). Close SolidWorks, start it again, " & _
            "make sure SOLIDWORKS CAM is ticked under Tools > Add-Ins, and run this macro again. Nothing was built."
        Exit Function
    End If
    ver = cwApp.GetVersion()
    If Err.Number <> 0 Then
        CamConnect = "STOP The SOLIDWORKS CAM application object did not answer ICWApp5.GetVersion (" & Err.Description & "). " & how
        Exit Function
    End If
    camRoute = note
    CamConnect = note & "; ICWApp5.GetVersion " & ver & "; ICWApp5.GetServicePack " & CStr(cwApp.GetServicePack())
    Err.Clear
End Function

Private Sub SolidWorksQuiet(ByVal quiet As Boolean)
    ' The main builder's unattended settings: no dimension-value box, no rebuild-error box, no save-with-errors box,
    ' rebuild errors stop instead of asking, and STEP AP214. Read first, put back at the end (also after a fatal stop).
    On Error Resume Next
    If quiet Then
        oldInputDim = app.GetUserPreferenceToggle(swInputDimValOnCreate)
        oldShowErrors = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
        oldWarnSave = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
        oldRebuildAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
        oldStepAP = app.GetUserPreferenceIntegerValue(swStepAP)
        prefsSaved = (Err.Number = 0)
        Err.Clear
        app.SetUserPreferenceToggle swInputDimValOnCreate, False
        app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
        app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
        app.SetUserPreferenceIntegerValue swRebuildErrorAction, swContinueResponse_Stop
        app.SetUserPreferenceIntegerValue swStepAP, 214
        AppendLog "setup", "SolidWorks settings", IIf(Err.Number = 0, "unattended settings on (put back at the end); STEP AP214", "some unattended settings refused: " & ErrText(Err.Number, Err.Description))
    ElseIf prefsSaved Then
        app.SetUserPreferenceToggle swInputDimValOnCreate, oldInputDim
        app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldShowErrors
        app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarnSave
        app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldRebuildAction
        app.SetUserPreferenceIntegerValue swStepAP, oldStepAP
        prefsSaved = False
    End If
    Err.Clear
End Sub

Private Function PickEdge(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal appendSel As Boolean) As Boolean
    ' SelectByID2 can return False yet select (main builder, select4-false-but-selected): the selection count decides.
    Dim before As Long, ok As Boolean
    On Error Resume Next
    before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    If Not appendSel Then before = 0
    ok = doc.Extension.SelectByID2("", "EDGE", x, y, z, appendSel, 0, Nothing, 0)
    If Not ok Then ok = (doc.SelectionManager.GetSelectedObjectCount2(-1) > before)
    Err.Clear
    PickEdge = ok
End Function

Private Sub CamQuiet(ByVal quiet As Boolean)
    ' ICWApp5.SilentMode and ICWApp5.SuppressProgressMessages keep CAM's own dialogs and progress boxes away while the
    ' macro runs; the event generator from ICWApp5.IGetEventNotifier answers a CAM message box with OK
    ' (ICWEventGenerator.SetResponse). Both settings are put back at the end.
    Dim events As Object, note As String
    If cwApp Is Nothing Then Exit Sub
    On Error Resume Next
    If quiet Then
        silentOld = cwApp.SilentMode
        If Err.Number = 0 Then
            cwApp.SilentMode = True
            silentSet = (Err.Number = 0)
        End If
        Err.Clear
        progressOld = cwApp.SuppressProgressMessages
        If Err.Number = 0 Then
            cwApp.SuppressProgressMessages = True
            progressSet = (Err.Number = 0)
        End If
        Err.Clear
        Set events = cwApp.IGetEventNotifier()
        If Not events Is Nothing Then events.SetResponse MSG_IDOK
        note = "ICWApp5.SilentMode " & IIf(silentSet, "on", "refused") & "; ICWApp5.SuppressProgressMessages " & _
            IIf(progressSet, "on", "refused") & "; ICWEventGenerator.SetResponse " & IIf(Err.Number = 0 And Not events Is Nothing, "OK", "not available")
        Err.Clear
        ' Lengths in the CAM document's units (mm after C02), not CAM's own default unit.
        unitOld = Q(cwApp, "ICWApp5").UseDocumentUnit
        If Err.Number = 0 Then
            Q(cwApp, "ICWApp5").UseDocumentUnit = True
            unitSet = (Err.Number = 0)
        End If
        note = note & "; ICWApp5.UseDocumentUnit " & IIf(unitSet, "on (was " & IIf(unitOld, "on", "off") & ")", "refused: " & ErrText(Err.Number, Err.Description))
        Err.Clear
        AppendLog "setup", "CAM quiet", note
    Else
        If silentSet Then cwApp.SilentMode = silentOld
        If progressSet Then cwApp.SuppressProgressMessages = progressOld
        If unitSet Then Q(cwApp, "ICWApp5").UseDocumentUnit = unitOld
        silentSet = False
        progressSet = False
        unitSet = False
    End If
    Err.Clear
End Sub

' ---------------------------------------------------------------- recipes
Private Function RecipeList() As String
    ' The Fusion ids (portal/cam-recipes.json) plus two SolidWorks-only ids (M12a chamfer, M13a Hole Wizard holes). Files are named SW-<id>.
    RecipeList = "P01-base,P01-stock,P01-originX,P01-originY,P01-originZ,P02-base,P02-axisX,P02-axisY,P02-axisZ,P03-base,P03-diameter,P03-flutes,P03-station,P04-base,P04-contour,P04-feed,P05-base,P05-post,M01a,M01b,M01c,M01d,M01e,M01f,M02a,M02b,M03a,M03b,M04a,M04b,M05a,M05b,M06a,M06b,M07a,M07b,M08a,M08b,M09a,M09b,M10a,M11a,M11b,M12a,M13a"
End Function


' Controlled recipe fields: top,originX,originY,originZ,axisX,axisY,axisZ,diameter,flutes,station,geometry,feed,post
Private Function PairValues(ByVal id As String) As Variant
    Select Case id
        Case "P01-base": PairValues = Split("1;0;0;8;0;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P01-stock": PairValues = Split("2;0;0;8;0;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P01-originX": PairValues = Split("1;1;0;8;0;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P01-originY": PairValues = Split("1;0;1;8;0;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P01-originZ": PairValues = Split("1;0;0;9;0;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P02-base": PairValues = Split("1;0;0;8;0;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P02-axisX": PairValues = Split("1;0;0;8;1;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P02-axisY": PairValues = Split("1;0;0;8;0;1;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P02-axisZ": PairValues = Split("1;0;0;8;0;0;-1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P03-base": PairValues = Split("1;0;0;8;0;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P03-diameter": PairValues = Split("1;0;0;8;0;0;1;7;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P03-flutes": PairValues = Split("1;0;0;8;0;0;1;6;4;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P03-station": PairValues = Split("1;0;0;8;0;0;1;6;3;5;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P04-base": PairValues = Split("1;0;0;8;0;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P04-contour": PairValues = Split("1;0;0;8;0;0;1;6;3;1;contour;800;M3AXIS-TUTORIAL", ";")
        Case "P04-feed": PairValues = Split("1;0;0;8;0;0;1;6;3;1;pocket;900;M3AXIS-TUTORIAL", ";")
        Case "P05-base": PairValues = Split("1;0;0;8;0;0;1;6;3;1;pocket;800;M3AXIS-TUTORIAL", ";")
        Case "P05-post": PairValues = Split("1;0;0;8;0;0;1;6;3;1;pocket;800;second installed post", ";")
        Case Else: PairValues = Empty
    End Select
End Function

Private Function NotScriptedReason(ByVal id As String) As String
    ' A recipe the SOLIDWORKS CAM API cannot express would be named here with the reason; with the 2026 listing every recipe is scripted.
    NotScriptedReason = ""
End Function

Private Function Kind(ByVal id As String) As String
    Select Case id
        Case "M07a", "M07b", "M08a", "M08b", "M09a", "M09b": Kind = "dome"
        Case "M12a": Kind = "chamfer"
        Case "M13a": Kind = "wizard"
        Case Else: Kind = "plate"
    End Select
End Function

Private Function TopOffset(ByVal id As String) As Double
    Dim values As Variant
    If Left$(id, 1) = "P" Then
        values = PairValues(id)
        TopOffset = Val(values(0))
        Exit Function
    End If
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
    Dim top As Double, values As Variant
    If Left$(id, 1) = "P" Then
        values = PairValues(id)
        OriginXyz = values(1) & "," & values(2) & "," & values(3)
        Exit Function
    End If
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
    ' "kind;tool;rpm;feed;detail;p1;p2;p3;p4" joined by "|". kind is our neutral name; p1.. are the numbers the CAM steps set:
    ' face: stepover. pocket: stepover, stepdown. adaptive2d: optimal load, radial and axial stock to leave, stepdown.
    ' contour: stepdown, depth below the bottom, tabs (1 = rectangular 5 x 2 every 50). drill: break-through, peck (0 = no peck).
    ' chamfer: chamfer length. adaptive3d: optimal load, stepdown, radial and axial stock to leave. parallel: stepover, angle.
    ' scallop: stepover.
    Dim adaptive As String
    adaptive = "adaptive3d;1;10000;1000;optimal load 1, stepdown 2, stock to leave radial 0.5 axial 0.5;1;2;0.5;0.5"
    If Left$(id, 1) = "P" Then
        If id = "P04-contour" Then
            Ops = "contour;1;10000;800;whole-part plan;3;1;0"
        Else
            Ops = "pocket;1;10000;800;whole-part plan;2.4;2"
        End If
        Exit Function
    End If
    Select Case id
        Case "M02a": Ops = "face;1;10000;1000;stepover 4.5;4.5"
        Case "M02b": Ops = "face;1;10000;1000;stepover 3;3"
        Case "M03a": Ops = "adaptive2d;1;10000;1000;pocket floor loop, optimal load 1, stock to leave radial 0.3 axial 0.2, stepdown 2;1;0.3;0.2;2"
        Case "M03b": Ops = "adaptive2d;1;10000;1000;pocket floor loop, optimal load 1.5, stock to leave radial 0.3 axial 0.2, stepdown 2;1.5;0.3;0.2;2"
        Case "M04a": Ops = "pocket;1;10000;800;pocket floor loop, stepover 2.4, stepdown 2;2.4;2"
        Case "M04b": Ops = "pocket;1;10000;800;pocket floor loop, stepover 3, stepdown 2;3;2"
        Case "M05a": Ops = "contour;1;10000;1000;outer loop, 1 below bottom, stepdown 3;3;1;0"
        Case "M05b": Ops = "contour;1;10000;1000;outer loop, 1 below bottom, stepdown 3, tabs rectangular 5 x 2 every 50;3;1;1"
        Case "M06a": Ops = "drill;3;10000;200;four 6 mm holes, break-through 1, drilling - rapid out;1;0"
        Case "M06b": Ops = "drill;3;10000;200;four 6 mm holes, break-through 1, deep drilling - full retract, peck 3;1;3"
        Case "M07a": Ops = adaptive
        Case "M07b": Ops = "adaptive3d;1;10000;1000;optimal load 1, stepdown 3, stock to leave radial 0.5 axial 0.5;1;3;0.5;0.5"
        Case "M08a": Ops = adaptive & "|parallel;2;10000;1200;stepover 0.5, pass direction 0 degrees;0.5;0"
        Case "M08b": Ops = adaptive & "|parallel;2;10000;1200;stepover 0.5, pass direction 90 degrees;0.5;90"
        Case "M09a": Ops = adaptive & "|scallop;2;10000;1200;stepover 0.3;0.3"
        Case "M09b": Ops = adaptive & "|scallop;2;10000;1200;stepover 0.5;0.5"
        Case "M10a"
            If setupNo = 1 Then Ops = "pocket;1;10000;800;pocket floor loop, stepover 2.4, stepdown 2;2.4;2" Else Ops = "face;1;10000;1000;stepover 4.5;4.5"
        Case "M11a", "M11b": Ops = "contour;1;10000;1000;outer loop, 1 below bottom, stepdown 3;3;1;0"
        Case "M12a": Ops = "chamfer;4;10000;600;1 x 45 degree top edges;1"
        Case "M13a": Ops = "drill;3;10000;200;four 6 mm Hole Wizard holes, found by Extract Machinable Features, break-through 1;1;0"
        Case Else: Ops = ""
    End Select
End Function

Private Function HasTools(ByVal id As String) As Boolean
    HasTools = (Len(Ops(id, 1)) > 0 Or Len(PostName(id)) > 0)
End Function

Private Function OutName(ByVal id As String) As String
    OutName = "SW-" & id
End Function

Private Function PostName(ByVal id As String) As String
    If Left$(id, 1) = "P" Then PostName = "M3AXIS-TUTORIAL"
    If id = "M11a" Then PostName = "Fanuc"
    If id = "M11b" Then PostName = "Haas"
End Function

' ---------------------------------------------------------------- one recipe
Private Sub RunRecipe(ByVal id As String)
    Dim status As String, message As String, started As Double, files As String, fs As Object
    Dim reason As String, saved As Boolean
    On Error GoTo Failed
    currentId = id
    started = Timer
    recipeStart = started
    planUsed = False: toolpathsOk = False
    stepJson = "": failedStep = "": softFailed = "": holeNote = "": readbackJson = "": files = "[]": geometryJson = "": geometryProblem = "": rowNotes = ""
    camScale = 1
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
    If planUsed And toolpathsOk And (Len(failedStep) = 0 Or InStr(failedStep, "time budget") > 0) Then
        ' Owner (2026-12-01): a part with SOLIDWORKS CAM's own operations and real toolpaths is a good part, with its own
        ' status, not a failure; the row says the operations are CAM's plan, not the recipe's.
        status = "ok-cam-plan"
        message = "operations: SOLIDWORKS CAM's own plan, not the recipe's; toolpaths generated" & IIf(Len(failedStep) > 0, "; stopped after the toolpaths by the 2-minute budget", "")
    ElseIf Len(failedStep) > 0 Then
        status = "failed"
        message = "CAM step " & failedStep & " failed (the part and STEP were still saved)"
    ElseIf Len(softFailed) > 0 Then
        status = "failed"
        message = "CAM step " & softFailed & " failed; the later CAM steps still ran (the part and STEP were still saved)"
    Else
        status = "ok"
    End If
    stepLabel = id & ": GeometryCheck"
    If id <> "P04-contour" Then GeometryCheck id
    If Len(geometryProblem) > 0 Then
        status = "failed"
        message = geometryProblem & IIf(Len(message) > 0, "; " & message, "")
    End If
    stepLabel = id & ": Save"
    SavePartAndStep id
    saved = True
    files = "[""" & OutName(id) & ".sldprt"",""" & OutName(id) & ".step""" & ExtraFiles(id) & "]"
    GoTo Finished
Failed:
    ' One line names the step, the member called and the HRESULT; the run goes on with the next recipe.
    message = stepLabel & ": " & Err.Description
    AppendLog id, stepLabel, "failed: " & ErrText(Err.Number, Err.Description)
    status = "failed"
    files = "[]"
    Resume Finished
Finished:
    On Error Resume Next
    If status = "failed" And saved And Len(geometryProblem) = 0 Then
        ' Only CAM failed: the part and STEP are good and kept.
        files = "[""" & OutName(id) & ".sldprt"",""" & OutName(id) & ".step""" & ExtraFiles(id) & "]"
    ElseIf status = "failed" Then
        files = "[]"
        Set fs = CreateObject("Scripting.FileSystemObject")
        If fs.FileExists(runFolder & "\" & OutName(id) & ".sldprt") Then fs.DeleteFile runFolder & "\" & OutName(id) & ".sldprt"
        If fs.FileExists(runFolder & "\" & OutName(id) & ".step") Then fs.DeleteFile runFolder & "\" & OutName(id) & ".step"
    End If
    ReleaseCam
    CloseRecipeDoc
    Err.Clear
    PersistRow id, status, message, files, Timer - started
    AppendLog id, "recipe complete", status
End Sub

Private Sub CloseRecipeDoc()
    ' Closes this recipe's part without saving (it was saved, or it is not wanted), so the next recipe starts with no
    ' document of ours open; a document still active under the same title afterwards is logged.
    Dim title As String, still As Object
    On Error Resume Next
    If doc Is Nothing Then Exit Sub
    title = doc.GetTitle()
    Set doc = Nothing
    If Len(title) = 0 Then Exit Sub
    app.CloseDoc title
    Err.Clear
    Set still = app.ActiveDoc
    If Not still Is Nothing Then
        If still.GetTitle() = title Then AppendLog currentId, "close", "ISldWorks.CloseDoc left " & title & " open; ISldWorks.QuitDoc tried": app.QuitDoc title
    End If
    Err.Clear
End Sub

Private Function ErrText(ByVal n As Long, ByVal description As String) As String
    ' "HRESULT 0x800A01B6 Object doesn't support this property or method". A VBA error number (1..65535) is shown as
    ' the HRESULT VBA reports for it (0x800A0000 + number); a check of this macro is 0x80040201.
    Dim h As Long
    h = n
    If h > 0 And h < 65536 Then h = h Or VBA_HRESULT_BASE
    ErrText = "HRESULT 0x" & Right$("00000000" & Hex$(h), 8) & IIf(n = CHECK_ERR, " (macro check)", "") & " " & description
End Function

Private Function EnsureActive() As String
    ' CAM works on SolidWorks' active document: this recipe's part is activated (ISldWorks.ActivateDoc3) and checked
    ' (ISldWorks.ActiveDoc) before any CAM call. Returns "" or what is wrong.
    Dim e As Long, act As Object, title As String
    On Error Resume Next
    If doc Is Nothing Then EnsureActive = "no part document": Exit Function
    title = doc.GetTitle()
    Set act = app.ActiveDoc
    If Not act Is Nothing Then
        If act.GetTitle() = title Then Exit Function
    End If
    Err.Clear
    app.ActivateDoc3 title, False, 1, e
    Set act = Nothing
    Set act = app.ActiveDoc
    If act Is Nothing Then
        EnsureActive = "ISldWorks.ActivateDoc3(" & title & ") left no active document (error " & CStr(e) & ")"
    ElseIf act.GetTitle() <> title Then
        EnsureActive = "the active document is " & act.GetTitle() & ", not this recipe's " & title & " (ISldWorks.ActivateDoc3 error " & CStr(e) & ")"
    End If
    Err.Clear
End Function

Private Sub ReleaseCam()
    Dim i As Long
    ClearQCache
    Set cwDoc = Nothing
    Set cwMach = Nothing
    Set cwCrib = Nothing
    For i = 1 To 2
        Set cwSetup(i) = Nothing
        Set cwOpSetup(i) = Nothing
    Next i
    For i = 1 To 4
        Set cwTool(i) = Nothing
    Next i
    Set opObjs = Nothing
    Set opSpecs = Nothing
    axisOne = Empty
End Sub

Private Function ExtraFiles(ByVal id As String) As String
    ' A posted program (<id>__fanuc.nc) is listed only if the CAM step really wrote it.
    Dim fs As Object, s As String, post As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    post = LCase$(PostName(id))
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
        ",""cam_route"":" & Quote(camRoute) & ",""cam_steps"":[" & stepJson & "]"
    If status <> "not_scripted" Then row = row & ",""expected"":" & ExpectedJson(id) & ",""readback"":" & IIf(Len(readbackJson) > 0, readbackJson, "null")
    If Left$(id, 1) = "P" Then row = row & ",""pair_requested"":" & Quote(Join(PairValues(id), ";"))
    If Len(rowNotes) > 0 Then row = row & ",""notes"":" & Quote(rowNotes)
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
    Dim h As Double, top As Double, s As String, k As Long, parts As Variant, f As Variant, o As String, setupNo As Long, tools As String
    h = PartHeight(id)
    top = TopOffset(id)
    s = "{""part"":" & Quote(Kind(id)) & ",""part_bounds_mm"":{""x"":[-30,30],""y"":[-20,20],""z"":[0," & Trim$(Str$(h)) & "]}" & _
        ",""stock"":{""mode"":""bounding box with offsets"",""side_offset_mm"":2,""top_offset_mm"":" & Trim$(Str$(top)) & ",""bottom_offset_mm"":0" & _
        ",""size_mm"":[64,44," & Trim$(Str$(h + top)) & "]}" & _
        ",""machine"":""Mill, mm"",""post"":" & Quote(PostName(id)) & ",""setups"":["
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
    tools = "[]"
    If HasTools(id) Then
        tools = "[{""n"":1,""type"":""flat end mill"",""dia"":6,""flutes"":3},{""n"":2,""type"":""ball end mill"",""dia"":6,""flutes"":2},{""n"":3,""type"":""drill"",""dia"":6,""tip_deg"":118}"
        If id = "M12a" Then tools = tools & ",{""n"":4,""type"":""chamfer mill"",""dia"":6,""tip_deg"":90}"
        tools = tools & "]"
    End If
    s = s & "],""tools"":" & tools & ",""toolpaths_saved_in_part"":" & IIf(Len(Ops(id, 1)) > 0, "true", "false") & "}"
    ExpectedJson = s
End Function

' ---------------------------------------------------------------- CAM interfaces
' Late binding reaches only an object's default interface. SOLIDWORKS CAM objects implement several (a part document is
' ICWPartDoc2 and ICWDoc3; field run 2026-12-01: "Object doesn't support this property or method" at ICWDoc3.SetDocUnits).
' Q asks the object for the interface named at the call (COM QueryInterface by IID, IIDs from the type-library listing)
' and returns that view of it; when the object does not have it, the object itself, so the call fails as before.
' When QueryInterface refuses, the interface and its HRESULT are kept in qMisses, which the step's failure line shows.
Private Function Q(ByVal obj As Object, ByVal iface As String) As Object
    Dim hr As Long
    Set Q = QView(obj, iface, hr)
    If hr <> 0 Then
        If InStr(qMisses, iface & " ") = 0 Then qMisses = qMisses & IIf(Len(qMisses) > 0, ", ", "") & iface & " 0x" & Right$("00000000" & Hex$(hr), 8)
    End If
End Function

Private Function QView(ByVal obj As Object, ByVal iface As String, ByRef hr As Long) As Object
    ' hr: 0 = the view was given; else the QueryInterface HRESULT (E_POINTER 0x80004003 for no object, 0x80004002 refused).
    Dim iid As String, g(0 To 15) As Byte, ptr As LongPtr, view As Object
    Set QView = obj
    hr = E_POINTER
    If obj Is Nothing Then Exit Function
    hr = E_INVALIDARG
    iid = CamIid(iface)
    If Len(iid) = 0 Then Exit Function
    If IIDFromString(StrPtr(iid), g(0)) <> 0 Then Exit Function
    hr = QueryIface(ObjPtr(obj), VarPtr(g(0)), ptr)
    If hr = 0 And ptr = 0 Then hr = E_NOINTERFACE
    If hr <> 0 Then Exit Function
    ' A cached view of this object for this interface is used again (the view keeps the object alive).
    If qCache Is Nothing Then Set qCache = CreateObject("Scripting.Dictionary")
    If qHeld Is Nothing Then Set qHeld = New Collection
    If qCache.Exists(CStr(ObjPtr(obj)) & "|" & iface) Then
        VCall ptr, 2
        Set QView = qCache(CStr(ObjPtr(obj)) & "|" & iface)(1)
        Exit Function
    End If
    ' SOLIDWORKS CAM objects answer late-bound names for their default interface only (field run 2026-12-01: after a
    ' successful QueryInterface for ICWDoc3, SetDocUnits was still "doesn't support"). So the interface pointer is
    ' wrapped with its own type information (oleaut32 CreateStdDispatch): that view knows every member of the interface
    ' and calls it through the interface's vtable. When the wrapper cannot be made, the plain QueryInterface view is used.
    Set view = StdView(ptr, VarPtr(g(0)), CamTypeLib())
    If view Is Nothing Then
        CopyMemory view, ptr, PTR_SIZE
        Set QView = view
        Exit Function
    End If
    qCache.Add CStr(ObjPtr(obj)) & "|" & iface, Array(obj, view)
    qHeld.Add ptr
    Set QView = view
End Function

Public Function StdViewSelfTest() As String
    ' Test entry (outside SolidWorks): a Scripting.Dictionary viewed as IDictionary through StdView.
    Dim d As Object, g(0 To 15) As Byte, ptr As LongPtr, pti As LongPtr, ptl As LongPtr, idx As Long, v As Object, i As Long, s As String
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "a", 1
    If VCall(ObjPtr(d), 4, 0&, 0&, VarPtr(pti)) <> 0 Or pti = 0 Then StdViewSelfTest = "no typeinfo": Exit Function
    VCall pti, 18, VarPtr(ptl), VarPtr(idx)
    VCall pti, 2
    IIDFromString StrPtr("{42C642C1-97E1-11CF-978F-00A02463E06F}"), g(0)
    For i = 1 To 300
        ptr = 0
        If QueryIface(ObjPtr(d), VarPtr(g(0)), ptr) <> 0 Then StdViewSelfTest = "no QI": Exit Function
        Set v = StdView(ptr, VarPtr(g(0)), ptl)
        If v Is Nothing Then StdViewSelfTest = "no view": Exit Function
        v.Add "k" & CStr(i), i
        s = CStr(v.Count) & " " & CStr(v.Item("k" & CStr(i)))
        Set v = Nothing
        VCall ptr, 2
    Next i
    VCall ptl, 2
    StdViewSelfTest = "count=" & CStr(d.Count) & " last=" & s
End Function

Private Function StdView(ByVal ptr As LongPtr, ByVal iidPtr As LongPtr, ByVal ptl As LongPtr) As Object
    ' ITypeLib::GetTypeInfoOfGuid (slot 6) -> the dispinterface; for a dual one its vtable interface via
    ' GetRefTypeOfImplType(-1) (slot 8) and GetRefTypeInfo (slot 14); CreateStdDispatch over the interface pointer;
    ' then QueryInterface the result for IDispatch, which VBA's late binding needs.
    Dim ptiD As LongPtr, ptiI As LongPtr, href As Long, unk As LongPtr, disp As LongPtr, g(0 To 15) As Byte, o As Object
    If ptl = 0 Or ptr = 0 Then Exit Function
    If VCall(ptl, 6, iidPtr, VarPtr(ptiD)) <> 0 Or ptiD = 0 Then Exit Function
    If VCall(ptiD, 8, -1&, VarPtr(href)) = 0 Then
        If VCall(ptiD, 14, href, VarPtr(ptiI)) <> 0 Then ptiI = 0
    End If
    If ptiI = 0 Then
        ptiI = ptiD
    Else
        VCall ptiD, 2
    End If
    If CreateStdDispatch(0, ptr, ptiI, unk) <> 0 Then unk = 0
    VCall ptiI, 2
    If unk = 0 Then Exit Function
    IIDFromString StrPtr("{00020400-0000-0000-C000-000000000046}"), g(0)
    If QueryIface(unk, VarPtr(g(0)), disp) <> 0 Then disp = 0
    VCall unk, 2
    If disp = 0 Then Exit Function
    CopyMemory o, disp, PTR_SIZE
    Set StdView = o
End Function

Private Function CamTypeLib() As LongPtr
    ' SOLIDWORKS CAM's type library (CAMWORKSLib, cwapiu.dll), once per run: the library of the CWApp object's type
    ' information, else the registered library by its LIBID.
    Dim pti As LongPtr, ptl As LongPtr, idx As Long, g(0 To 15) As Byte, ptiTest As LongPtr
    If camTlb <> 0 Then CamTypeLib = camTlb: Exit Function
    On Error Resume Next
    If Not cwApp Is Nothing Then
        If VCall(ObjPtr(cwApp), 4, 0&, 0&, VarPtr(pti)) = 0 And pti <> 0 Then
            If VCall(pti, 18, VarPtr(ptl), VarPtr(idx)) <> 0 Then ptl = 0
            VCall pti, 2
        End If
    End If
    If ptl <> 0 Then
        ' The right library holds ICWDoc3.
        IIDFromString StrPtr(CamIid("ICWDoc3")), g(0)
        If VCall(ptl, 6, VarPtr(g(0)), VarPtr(ptiTest)) = 0 And ptiTest <> 0 Then
            VCall ptiTest, 2
        Else
            VCall ptl, 2
            ptl = 0
        End If
    End If
    If ptl = 0 Then
        IIDFromString StrPtr("{FE488661-0BD8-11D6-2012-2018CE99E55F}"), g(0)
        If LoadRegTypeLib(g(0), 19, 0, 0, ptl) <> 0 Then
            ptl = 0
            If LoadRegTypeLib(g(0), 25, 0, 0, ptl) <> 0 Then ptl = 0
        End If
    End If
    camTlb = ptl
    CamTypeLib = ptl
    If ptl <> 0 Then AppendLog "setup", "CAM type library", "found: calls reach every CAM interface through its own type information" Else AppendLog "setup", "CAM type library", "not found: calls use the objects' default interfaces only"
End Function

Private Sub ClearQCache()
    ' Per recipe: drop the wrapped views, then release the interface pointers they wrapped.
    Dim p As Variant
    Set qCache = Nothing
    If Not qHeld Is Nothing Then
        For Each p In qHeld
            VCall CLngPtr(p), 2
        Next p
    End If
    Set qHeld = Nothing
End Sub

Private Function VCall(ByVal obj As LongPtr, ByVal index As Long, ParamArray args() As Variant) As Long
    ' A call through vtable slot index (DispCallFunc); returns the HRESULT or the returned Long.
    Dim n As Long, i As Long, vt() As Integer, pv() As LongPtr, v() As Variant, res As Variant, hr As Long
    n = UBound(args) - LBound(args) + 1
    ReDim vt(0 To IIf(n > 0, n - 1, 0))
    ReDim pv(0 To IIf(n > 0, n - 1, 0))
    ReDim v(0 To IIf(n > 0, n - 1, 0))
    For i = 0 To n - 1
        v(i) = args(LBound(args) + i)
        vt(i) = VarType(v(i))
        pv(i) = VarPtr(v(i))
    Next i
    hr = DispCallFunc(obj, CLngPtr(index) * PTR_SIZE, 4, vbLong, n, vt(0), pv(0), res)
    If hr <> 0 Then VCall = hr Else VCall = CLng(res)
End Function

Private Function DispIdOf(ByVal obj As Object, ByVal member As String, ByRef dispid As Long) As Long
    ' IDispatch::GetIDsOfNames (vtable slot 5) on this exact interface pointer: does late binding find the member, and
    ' under which DISPID? Read-only, nothing is called. Returns the HRESULT (0 = found; 0x80020006 = unknown name).
    Dim nullIid(0 To 15) As Byte, namePtr As LongPtr, id As Long, i As Long
    Dim vt(0 To 4) As Integer, pv(0 To 4) As LongPtr, a(0 To 4) As Variant, ret As Variant, hr As Long
    dispid = -1
    DispIdOf = E_POINTER
    If obj Is Nothing Then Exit Function
    namePtr = StrPtr(member)
    a(0) = VarPtr(nullIid(0)): a(1) = VarPtr(namePtr): a(2) = CLng(1): a(3) = CLng(0): a(4) = VarPtr(id)
    For i = 0 To 4
        vt(i) = VarType(a(i))
        pv(i) = VarPtr(a(i))
    Next i
    hr = DispCallFunc(ObjPtr(obj), 5 * PTR_SIZE, 4, vbLong, 5, vt(0), pv(0), ret)
    If hr <> 0 Then DispIdOf = hr: Exit Function
    DispIdOf = CLng(ret)
    If DispIdOf = 0 Then dispid = id
End Function

Private Function QueryIface(ByVal unk As LongPtr, ByVal iidPtr As LongPtr, ByRef result As LongPtr) As Long
    ' IUnknown::QueryInterface is vtable slot 0.
    Dim vt(0 To 1) As Integer, pv(0 To 1) As LongPtr, a(0 To 1) As Variant, ret As Variant, out As LongPtr, hr As Long
    a(0) = iidPtr: a(1) = VarPtr(out)
    vt(0) = VarType(a(0)): vt(1) = VarType(a(1))
    pv(0) = VarPtr(a(0)): pv(1) = VarPtr(a(1))
    hr = DispCallFunc(unk, 0, 4, vbLong, 2, vt(0), pv(0), ret)
    If hr <> 0 Then QueryIface = hr: Exit Function
    QueryIface = CLng(ret)
    result = out
End Function

Private Function CamIid(ByVal iface As String) As String
    Select Case iface
        Case "ICWAdv3xPatternProjectOp": CamIid = "{85566450-14AF-4A29-AB57-861848A3B177}"
        Case "ICWAdv3xRghMillOp": CamIid = "{B582EE19-1A43-4834-B9B7-3B2D0D969FB1}"
        Case "ICWAdv3xStepoverOp": CamIid = "{C31D6101-1CC3-4162-BF0B-0DC7D0FFC158}"
        Case "ICWAdvancePatternProjectParam": CamIid = "{133F6711-59FA-4863-9FEF-6FA9E858A5E3}"
        Case "ICWAdvanceRoughParam": CamIid = "{67EEBB57-FE31-41A4-B499-C66DE3C3BC73}"
        Case "ICWAdvanceStepOverParam": CamIid = "{E45FD02B-C3AE-4D90-8B31-9D4284D6E592}"
        Case "ICWApp5": CamIid = "{48486EBC-5879-4D75-9F56-BA1DE730A9DB}"
        Case "ICWBaseOpSetup": CamIid = "{FB4CC0E1-2AA4-11D6-A99F-00062999E55F}"
        Case "ICWBaseSetup": CamIid = "{FB4CC0DA-2AA4-11D6-A99F-00062999E55F}"
        Case "ICWCounterSinkTool2": CamIid = "{C45FDC30-F317-4265-9485-5A656E8BF3F3}"
        Case "ICWDoc3": CamIid = "{EF023226-D383-42DA-84FC-FC9243897FA7}"
        Case "ICWDrillOp": CamIid = "{4EDDCA7D-325A-11D6-A9A7-00062999E55F}"
        Case "ICWDrillTool": CamIid = "{7532C747-3BC4-11D6-A9AF-00062999E55F}"
        Case "ICWFaceMillOp": CamIid = "{D86E87F2-8432-4F2C-AD6E-67208E62B5CD}"
        Case "ICWFeature": CamIid = "{682686E4-3685-11D6-A9AA-00062999E55F}"
        Case "ICWFinishMillOp3": CamIid = "{86B3CEBB-97D6-461C-9A0D-E1047D826FBC}"
        Case "ICWMachine5": CamIid = "{3767818E-318E-4F18-BBD2-572DB04B45F0}"
        Case "ICWMillFeature": CamIid = "{682686E2-3685-11D6-A9AA-00062999E55F}"
        Case "ICWObject": CamIid = "{A417C671-34BD-11D6-A9A8-00062999E55F}"
        Case "ICWDispatchCollection": CamIid = "{670DD771-2C33-11D6-A9A1-00062999E55F}"
        Case "ICWMillMachine": CamIid = "{FB4CC0D2-2AA4-11D6-A99F-00062999E55F}"
        Case "ICWMillOperation3": CamIid = "{20DEC8D6-8B4F-4876-90CB-F2A8D87A9D78}"
        Case "ICWMillTool": CamIid = "{7532C746-3BC4-11D6-A9AF-00062999E55F}"
        Case "ICWMillWorkpiece": CamIid = "{C39E5BE7-A82A-4B02-B4DF-A23AD6C9162A}"
        Case "ICWNCParam4": CamIid = "{3DC6FB05-9C9F-42A4-8532-F1B7892CF3AA}"
        Case "ICWOpSetup3": CamIid = "{CE864DCA-ED48-41B7-B38D-3E56D63B372F}"
        Case "ICWOperation": CamIid = "{4EDDCA73-325A-11D6-A9A7-00062999E55F}"
        Case "ICWPartDoc2": CamIid = "{D437BB44-57C0-476B-865C-14CDF269B742}"
        Case "ICWRghMillOp": CamIid = "{4EDDCA80-325A-11D6-A9A7-00062999E55F}"
        Case "ICWRoughPatternParam": CamIid = "{9B1DB8A7-03CA-487F-92C1-DFB74B390B3A}"
        Case "ICWSetup": CamIid = "{FB4CC0D9-2AA4-11D6-A99F-00062999E55F}"
        Case "ICWTabCuttingData": CamIid = "{325FEADE-DBF8-4B03-8380-9B76453657D9}"
        Case "ICWTool": CamIid = "{7532C760-3BC4-11D6-A9AF-00062999E55F}"
        Case "ICWToolcrib4": CamIid = "{13729AC4-1FD1-4A2C-9F6F-D864BDDAF029}"
    End Select
End Function

' ---------------------------------------------------------------- the part template
' A fresh SolidWorks can have no default part template set, and its templates folder can be empty (field runs 2026-12-01).
' Found once per run, in this order:
'  1. SolidWorks itself: the default part template, then ISldWorks.GetDocumentTemplate for a part;
'  2. a recursive search (any case, *.prtdot) of the document-template folders (Tools > Options > File Locations),
'     ProgramData\SOLIDWORKS* (every version) and the SolidWorks install folder;
'  3. a choice remembered from an earlier run, else one file picker: "Pick any SolidWorks part template (.prtdot)";
'  4. last resort: ISldWorks.NewPart, SolidWorks' own blank part (BuildPart uses it when foundTemplate is "<NewPart>").
' A template in a personal folder is still refused by BuildPart.
Private Function PartTemplate() As String
    Dim fs As Object, folders As String, folder As Variant, tried As String, found As String, install As String
    Dim pd As String, sub1 As Object, picked As String, budget As Long
    If Len(foundTemplate) > 0 Then PartTemplate = foundTemplate: Exit Function
    Set fs = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    found = app.GetUserPreferenceStringValue(swDefaultTemplatePart)
    tried = "default part template"
    If Len(found) > 0 Then If Not fs.FileExists(found) Then found = ""
    If Len(found) = 0 Then
        found = app.GetDocumentTemplate(1, "", 0, 0#, 0#)
        tried = tried & "; GetDocumentTemplate"
        If Len(found) > 0 Then If Not fs.FileExists(found) Then found = ""
    End If
    Err.Clear
    If Len(found) = 0 Then
        folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
        pd = Environ$("ProgramData")
        If Len(pd) > 0 Then
            If fs.FolderExists(pd) Then
                For Each sub1 In fs.GetFolder(pd).SubFolders
                    If UCase$(Left$(sub1.Name, 10)) = "SOLIDWORKS" Then folders = folders & ";" & sub1.Path
                Next sub1
            End If
        End If
        install = app.GetExecutablePath()
        If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
        If Len(install) > 0 Then folders = folders & ";" & install
        If Len(Environ$("ProgramFiles")) > 0 Then folders = folders & ";" & Environ$("ProgramFiles") & "\SOLIDWORKS Corp"
        If Len(Environ$("PUBLIC")) > 0 Then folders = folders & ";" & Environ$("PUBLIC")
        If Len(pd) > 0 Then folders = folders & ";" & pd
        Err.Clear
        budget = 20000
        For Each folder In Split(folders, ";")
            folder = Trim$(CStr(folder))
            If Len(folder) > 0 And Len(found) = 0 Then
                tried = tried & "; " & folder & " (and below)"
                found = FindPrtdot(fs, CStr(folder), 0, budget)
            End If
        Next folder
    End If
    Err.Clear
    If Len(found) = 0 Then
        picked = GetSetting("DutchmanFixtures", "SolidWorksCAM", "PartTemplate", "")
        If Len(picked) > 0 Then If fs.FileExists(picked) Then found = picked
    End If
    If Len(found) = 0 And Not IsUnattended() Then
        found = PickTemplate()
        If Len(found) > 0 Then
            SaveSetting "DutchmanFixtures", "SolidWorksCAM", "PartTemplate", found
            tried = tried & "; picked by the user"
        End If
    End If
    Err.Clear
    On Error GoTo 0
    If Len(found) = 0 Then
        AppendLog "setup", "part template", "none found (looked in: " & tried & "); trying SolidWorks' built-in part"
        found = BuiltInPart()
    Else
        AppendLog "setup", "part template", "using " & fs.GetFileName(found) & " (" & tried & ")"
    End If
    foundTemplate = found
    PartTemplate = found
End Function

Private Function BuiltInPart() As String
    ' No template file anywhere (Default Templates empty and greyed out, 2026-12-01): try ISldWorks.NewPart, then
    ' NewDocument with an empty template; one test part is made and closed. If neither gives a part, the run stops with
    ' what to do, since nothing can be built.
    Dim test As Object
    On Error Resume Next
    Set test = app.NewPart()
    If Not test Is Nothing Then
        AppendLog "setup", "part template", "ISldWorks.NewPart made a part: used for every recipe"
        app.CloseDoc test.GetTitle()
        BuiltInPart = "<NewPart>"
        Exit Function
    End If
    AppendLog "setup", "part template", "ISldWorks.NewPart gave nothing (" & Err.Description & ")"
    Err.Clear
    Set test = app.NewDocument("", 0, 0#, 0#)
    If Not test Is Nothing Then
        AppendLog "setup", "part template", "NewDocument with an empty template made a part: used for every recipe"
        app.CloseDoc test.GetTitle()
        BuiltInPart = "<Empty>"
        Exit Function
    End If
    AppendLog "setup", "part template", "NewDocument with an empty template gave nothing (" & Err.Description & ")"
    Err.Clear
    BuiltInPart = MakeTemplate()
    If Len(BuiltInPart) > 0 Then Exit Function
    On Error GoTo 0
    Err.Raise CHECK_ERR, , "SolidWorks has no part template installed: run the SolidWorks installer > Modify and add templates"
End Function

Private Function MakeTemplate() As String
    ' Last route (owner: "make its own template"): open a part that ships with SolidWorks (samples, tutorial) read-only,
    ' delete every feature after the origin so no body is left, and save it as a part template in the neutral output
    ' root (never under the user's folder). Its units are the sample's; the builder gives every dimension in metres.
    Dim fs As Object, root As String, src As String, budget As Long, part As Object, feat As Object, afterOrigin As Boolean
    Dim e As Long, w As Long, folder As String, out As String, bodies As Variant, sub1 As Object, pd As String
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    root = fs.GetParentFolderName(runFolder)
    budget = 40000
    If Len(Environ$("ProgramFiles")) > 0 Then src = FindByExt(fs, Environ$("ProgramFiles") & "\SOLIDWORKS Corp", "sldprt", 0, budget)
    pd = Environ$("ProgramData")
    If Len(src) = 0 And Len(pd) > 0 Then
        For Each sub1 In fs.GetFolder(pd).SubFolders
            If Len(src) = 0 And UCase$(Left$(sub1.Name, 10)) = "SOLIDWORKS" Then src = FindByExt(fs, sub1.Path, "sldprt", 0, budget)
        Next sub1
    End If
    If Len(src) = 0 Then AppendLog "setup", "part template", "no part shipped with SolidWorks was found to make a template from": Exit Function
    Set part = app.OpenDoc6(src, 1, 3, "", e, w)
    If part Is Nothing Then AppendLog "setup", "part template", "could not open " & fs.GetFileName(src) & " (error " & CStr(e) & ")": Exit Function
    part.ClearSelection2 True
    Set feat = part.FirstFeature
    Do While Not feat Is Nothing
        If afterOrigin Then feat.Select2 True, -1
        If feat.GetTypeName2 = "OriginProfileFeature" Then afterOrigin = True
        Set feat = feat.GetNextFeature
    Loop
    If Not part.Extension.DeleteSelection2(3) Then part.EditDelete
    Err.Clear
    part.ForceRebuild3 False
    bodies = part.GetBodies2(0, False)
    If Not IsEmpty(bodies) Then
        AppendLog "setup", "part template", fs.GetFileName(src) & " still has a body after its features were deleted; not used"
        app.CloseDoc part.GetTitle()
        Exit Function
    End If
    folder = root & "\template"
    If Not fs.FolderExists(folder) Then fs.CreateFolder folder
    out = folder & "\FixtureCAM-Part.prtdot"
    If Not part.Extension.SaveAs(folder & "\FixtureCAM-Part.prtdot", 0, 1, Nothing, e, w) Then out = ""
    app.CloseDoc part.GetTitle()
    Err.Clear
    If Len(out) > 0 And fs.FileExists(out) Then
        AppendLog "setup", "part template", "made FixtureCAM-Part.prtdot from " & fs.GetFileName(src) & " (features deleted, no body)"
        MakeTemplate = out
    Else
        AppendLog "setup", "part template", "saving the made template failed (error " & CStr(e) & ")"
    End If
End Function

Private Function FindByExt(ByVal fs As Object, ByVal path As String, ByVal ext As String, ByVal depth As Long, ByRef budget As Long) As String
    Dim fileItem As Object, dirItem As Object, hit As String
    On Error Resume Next
    If depth > 8 Or budget <= 0 Then Exit Function
    If Not fs.FolderExists(path) Then Exit Function
    For Each fileItem In fs.GetFolder(path).Files
        budget = budget - 1
        If LCase$(fs.GetExtensionName(fileItem.Name)) = ext Then FindByExt = fileItem.Path: Exit Function
    Next fileItem
    For Each dirItem In fs.GetFolder(path).SubFolders
        budget = budget - 1
        hit = FindByExt(fs, dirItem.Path, ext, depth + 1, budget)
        If Len(hit) > 0 Then FindByExt = hit: Exit Function
        If budget <= 0 Then Exit Function
    Next dirItem
End Function

Private Function FindPrtdot(ByVal fs As Object, ByVal path As String, ByVal depth As Long, ByRef budget As Long) As String
    ' Depth-first, at most 8 levels and 20000 entries in all; the first *.prtdot (any case), preferring a file named Part.
    Dim fileItem As Object, dirItem As Object, hit As String
    On Error Resume Next
    If depth > 8 Or budget <= 0 Then Exit Function
    If Not fs.FolderExists(path) Then Exit Function
    For Each fileItem In fs.GetFolder(path).Files
        budget = budget - 1
        If LCase$(fs.GetExtensionName(fileItem.Name)) = "prtdot" Then
            If LCase$(fileItem.Name) = "part.prtdot" Then FindPrtdot = fileItem.Path: Exit Function
            If Len(hit) = 0 Then hit = fileItem.Path
        End If
    Next fileItem
    If Len(hit) > 0 Then FindPrtdot = hit: Exit Function
    For Each dirItem In fs.GetFolder(path).SubFolders
        budget = budget - 1
        hit = FindPrtdot(fs, dirItem.Path, depth + 1, budget)
        If Len(hit) > 0 Then FindPrtdot = hit: Exit Function
        If budget <= 0 Then Exit Function
    Next dirItem
End Function

Private Function PickTemplate() As String
    ' One file picker. SolidWorks' own open dialog first; else the Windows browse dialog that also lists files.
    Dim s As String, item As Object
    On Error Resume Next
    MsgBox "SolidWorks has no part template set, and none was found on this computer." & vbLf & _
        "In the next window, pick any SolidWorks part template (a .prtdot file), then click Open." & vbLf & _
        "It is remembered for next time.", vbInformation, "SolidWorks CAM fixtures"
    s = app.GetOpenFileName("Pick any SolidWorks part template (.prtdot)", "", "Part templates (*.prtdot)|*.prtdot|", 0, "", "")
    If Err.Number <> 0 Then
        Err.Clear
        Set item = CreateObject("Shell.Application").BrowseForFolder(0, "Pick any SolidWorks part template (.prtdot)", 16400, 17)   ' 16400 = browse-include-files + edit box
        If Not item Is Nothing Then s = item.Self.Path
    End If
    Err.Clear
    If LCase$(Right$(s, 7)) <> ".prtdot" Then s = ""
    PickTemplate = s
End Function

' ---------------------------------------------------------------- the part (regular SolidWorks API only)
Private Sub BuildPart(ByVal id As String)
    Dim template As String, why As String
    stepLabel = id & ": PartTemplate"
    template = PartTemplate()
    If template = "<NewPart>" Then
        stepLabel = id & ": ISldWorks.NewPart"
        Set doc = app.NewPart()
    ElseIf template = "<Empty>" Then
        stepLabel = id & ": ISldWorks.NewDocument (empty template)"
        Set doc = app.NewDocument("", 0, 0#, 0#)
    Else
        why = PersonalWhy(template)
        If Len(why) > 0 Then Err.Raise CHECK_ERR, , "The part template was refused because " & why & ". Pick a template in a neutral folder under Tools > Options > Default Templates. Nothing was built."
        stepLabel = id & ": ISldWorks.NewDocument"
        Set doc = app.NewDocument(template, 0, 0#, 0#)
    End If
    If doc Is Nothing Then Err.Raise CHECK_ERR, , "NewDocument returned nothing"
    Select Case Kind(id)
        Case "dome": BuildDome
        Case Else: BuildPlate Kind(id)
    End Select
End Sub

Private Sub SelectFrontPlane()
    Dim f As Object
    stepLabel = currentId & ": SelectFrontPlane IModelDoc2.FirstFeature"
    Set f = doc.FirstFeature
    Do While Not f Is Nothing
        If f.GetTypeName2() = "RefPlane" Then
            stepLabel = currentId & ": SelectFrontPlane IFeature.Select2"
            If Not f.Select2(False, 0) Then Err.Raise CHECK_ERR, , "Could not select the Front plane"
            Exit Sub
        End If
        Set f = f.GetNextFeature
    Loop
    Err.Raise CHECK_ERR, , "The part has no reference plane"
End Sub

Private Sub SelectTopFace(ByVal x As Double, ByVal y As Double, ByVal z As Double)
    stepLabel = currentId & ": SelectTopFace IModelDocExtension.SelectByRay"
    doc.ClearSelection2 True
    ' A ray down onto the top face at (x, y); Mark 0 as the Hole Wizard documentation asks.
    If Not doc.Extension.SelectByRay(x, y, z + 0.01, 0#, 0#, -1#, 0.0005, swSelFACES, False, 0, 0) Then Err.Raise CHECK_ERR, , "Top face not found at the ray"
End Sub

Private Sub BaseBlock(ByVal heightM As Double)
    Dim f As Object
    SelectFrontPlane
    stepLabel = currentId & ": BaseBlock ISketchManager.InsertSketch"
    doc.SketchManager.InsertSketch True
    stepLabel = currentId & ": BaseBlock ISketchManager.CreateCenterRectangle"
    doc.SketchManager.CreateCenterRectangle 0#, 0#, 0#, 0.03, 0.02, 0#
    doc.SketchManager.InsertSketch True
    stepLabel = currentId & ": BaseBlock IFeatureManager.FeatureExtrusion3"
    Set f = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, heightM, 0.01, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    If f Is Nothing Then Err.Raise CHECK_ERR, , "FeatureExtrusion3 returned no feature (base 60 x 40)"
End Sub

Private Sub BuildPlate(ByVal how As String)
    Dim f As Object
    BaseBlock 0.015
    ' The 30 x 20 pocket, corners R5, 5 deep: four lines and four quarter arcs on the top face.
    SelectTopFace 0.027, 0#, 0.015
    stepLabel = currentId & ": Pocket ISketchManager.InsertSketch"
    FaceSketchBegin
    stepLabel = currentId & ": Pocket ISketchManager.CreateLine"
    If currentId = "P04-contour" Then
        SkLine -0.04, -0.01, 0.015, 0.01, -0.01
        SkLine 0.01, -0.01, 0.015, 0.01, 0.01
        SkLine 0.01, 0.01, 0.015, -0.04, 0.01
        SkLine -0.04, 0.01, 0.015, -0.04, -0.01
    Else
    SkLine -0.01, -0.01, 0.015, 0.01, -0.01
    SkLine 0.015, -0.005, 0.015, 0.015, 0.005
    SkLine 0.01, 0.01, 0.015, -0.01, 0.01
    SkLine -0.015, 0.005, 0.015, -0.015, -0.005
    stepLabel = currentId & ": Pocket ISketchManager.CreateArc"
    SkArc 0.01, -0.005, 0.01, -0.01, 0.015, -0.005, 0.015
    SkArc 0.01, 0.005, 0.015, 0.005, 0.01, 0.01, 0.015
    SkArc -0.01, 0.005, -0.01, 0.01, -0.015, 0.005, 0.015
    SkArc -0.01, -0.005, -0.015, -0.005, -0.01, -0.01, 0.015
    End If
    FaceSketchEnd
    stepLabel = currentId & ": Pocket IFeatureManager.FeatureCut4"
    Set f = doc.FeatureManager.FeatureCut4(True, False, False, swEndCondBlind, 0, 0.005, 0.01, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, False, False, False, 0, 0#, False, False)
    If f Is Nothing Then Err.Raise CHECK_ERR, , "FeatureCut4 returned no feature (pocket)"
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
    stepLabel = currentId & ": Holes ISketchManager.InsertSketch"
    FaceSketchBegin
    stepLabel = currentId & ": Holes ISketchManager.CreateCircleByRadius"
    SkCircle 0.022, 0.014, 0.015, 0.003
    SkCircle -0.022, 0.014, 0.015, 0.003
    SkCircle -0.022, -0.014, 0.015, 0.003
    SkCircle 0.022, -0.014, 0.015, 0.003
    FaceSketchEnd
    stepLabel = currentId & ": Holes IFeatureManager.FeatureCut4"
    Set f = doc.FeatureManager.FeatureCut4(True, False, False, swEndCondThroughAll, 0, 0.01, 0.01, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, False, False, False, 0, 0#, False, False)
    If f Is Nothing Then Err.Raise CHECK_ERR, , "FeatureCut4 returned no feature (holes)"
End Sub

Private Sub HoleWizardHoles()
    ' M13a: the four holes as Hole Wizard holes (ISO, drill sizes, 6.0, through all). The enum values are on SolidWorks' pages
    ' (see API-COVERAGE.md); the size string "6.0" is NOT confirmed there, so a refusal falls back to plain cut holes and says so.
    Dim f As Object, xs As Variant, ys As Variant, i As Long, vol As Double
    On Error GoTo Plain
    xs = Array(0.022, -0.022, -0.022, 0.022)
    ys = Array(0.014, 0.014, -0.014, -0.014)
    doc.ClearSelection2 True
    stepLabel = currentId & ": HoleWizard IModelDocExtension.SelectByRay"
    For i = 0 To 3
        If Not doc.Extension.SelectByRay(xs(i), ys(i), 0.025, 0#, 0#, -1#, 0.0005, swSelFACES, (i > 0), 0, 0) Then Err.Raise CHECK_ERR, , "face not found at hole " & CStr(i + 1)
    Next i
    stepLabel = currentId & ": IFeatureManager.HoleWizard5"
    Set f = doc.FeatureManager.HoleWizard5(swWzdHole, swStandardISO, swStandardISODrillSizes, "6.0", swEndCondThroughAll, 0.006, 0.015, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, -1#, "", False, True, True, True, True, False)
    If f Is Nothing Then Err.Raise CHECK_ERR, , "HoleWizard5 returned no feature"
    ' Hole Wizard places its holes at the selection points; four 6 mm through holes leave the plate volume of the key.
    stepLabel = currentId & ": HoleWizard IModelDocExtension.CreateMassProperty"
    vol = doc.Extension.CreateMassProperty().Volume * 1000000000#
    If Abs(vol - 31410.8408854) > 31.4 Then
        doc.ClearSelection2 True
        f.Select2 False, 0
        doc.EditDelete
        Err.Raise CHECK_ERR, , "the Hole Wizard feature left a volume of " & Num(vol, "0.00") & " mm3, not 31410.84 (feature deleted)"
    End If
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
    ' 1 x 45 on the four top outer edges. Options 4 (tangent propagation) as the main builder, then its flip retry (5),
    ' then 0 and 1; the first that makes a feature is kept and logged.
    Dim f As Object, opts As Variant, i As Long
    opts = Array(4, 5, 0, 1)
    For i = 0 To UBound(opts)
        doc.ClearSelection2 True
        stepLabel = currentId & ": Chamfer IModelDocExtension.SelectByID2"
        If Not PickEdge(0#, 0.02, 0.015, False) Then Err.Raise CHECK_ERR, , "chamfer edge 1 not selected"
        If Not PickEdge(0#, -0.02, 0.015, True) Then Err.Raise CHECK_ERR, , "chamfer edge 2 not selected"
        If Not PickEdge(0.03, 0#, 0.015, True) Then Err.Raise CHECK_ERR, , "chamfer edge 3 not selected"
        If Not PickEdge(-0.03, 0#, 0.015, True) Then Err.Raise CHECK_ERR, , "chamfer edge 4 not selected"
        stepLabel = currentId & ": Chamfer IFeatureManager.InsertFeatureChamfer"
        Set f = doc.FeatureManager.InsertFeatureChamfer(CLng(opts(i)), swChamferAngleDistance, 0.001, PI_OVER_4, 0#, 0#, 0#, 0#)
        If Not f Is Nothing Then
            If i > 0 Then AppendLog currentId, "chamfer", "made with options " & CStr(opts(i))
            Exit Sub
        End If
    Next i
    Err.Raise CHECK_ERR, , "InsertFeatureChamfer returned no feature (options 4, 5, 0, 1)"
End Sub

' A sketch on a face has its own frame: points are given in model metres and mapped through the active sketch's
' ModelToSketchTransform (field run 2026-12-01: drawn in model coordinates, the pocket profile came out wrong and the cut
' made nothing). AddToDB keeps SolidWorks from snapping the new points to nearby geometry. Arcs take the short way
' between their ends in the sketch's own orientation.
Private Sub FaceSketchBegin()
    doc.SketchManager.InsertSketch True
    stepLabel = stepLabel & " / ISketch.ModelToSketchTransform"
    Set sketchXf = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    If sketchXf Is Nothing Then Err.Raise CHECK_ERR, , "the face sketch has no ModelToSketchTransform"
    sketchAddToDB = doc.SketchManager.AddToDB
    doc.SketchManager.AddToDB = True
End Sub

Private Sub FaceSketchEnd()
    doc.SketchManager.AddToDB = sketchAddToDB
    doc.SketchManager.InsertSketch True
    Set sketchXf = Nothing
End Sub

Private Function SkPt(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Model metres -> sketch coordinates, from the transform's own matrix (IMathTransform.ArrayData: rotation 0-8,
    ' translation 9-11, scale 12; row-vector convention local = (p x R) * scale + translation). MathPoint.MultiplyTransform
    ' returned (0,0,0) for every point on some SolidWorks revisions (main builder field runs; CAM field run 2026-12-01:
    ' every pocket line had zero length and CreateLine made nothing), so it is only the fallback here.
    Dim m As Variant, f As Long, s As Double, j As Long, r(0 To 2) As Double, d(0 To 2) As Double, mp As Object
    On Error Resume Next
    m = sketchXf.ArrayData
    On Error GoTo 0
    If MatrixUsable(m) Then
        f = LBound(m)
        s = CDbl(m(f + 12))
        For j = 0 To 2
            r(j) = (x * CDbl(m(f + j)) + y * CDbl(m(f + 3 + j)) + z * CDbl(m(f + 6 + j))) * s + CDbl(m(f + 9 + j))
        Next j
        SkPt = Array(r(0), r(1), r(2))
        Exit Function
    End If
    d(0) = x: d(1) = y: d(2) = z
    Set mp = app.GetMathUtility().CreatePoint(d)
    Set mp = mp.MultiplyTransform(sketchXf)
    m = mp.ArrayData
    SkPt = Array(CDbl(m(LBound(m))), CDbl(m(LBound(m) + 1)), CDbl(m(LBound(m) + 2)))
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' 13 numbers, an orthonormal rotation and a non-zero scale.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
    If Not IsArray(matrix) Then Exit Function
    first = LBound(matrix)
    If UBound(matrix) - first < 12 Then Exit Function
    For i = 0 To 12
        If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
    For i = 0 To 2
        For j = 0 To 2
            dot = 0#
            For k = 0 To 2
                dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
            expected = 0#
            If i = j Then expected = 1#
            If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
    MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Sub SkLine(ByVal x1 As Double, ByVal y1 As Double, ByVal z As Double, ByVal x2 As Double, ByVal y2 As Double)
    Dim a As Variant, b As Variant
    a = SkPt(x1, y1, z): b = SkPt(x2, y2, z)
    If doc.SketchManager.CreateLine(a(0), a(1), 0#, b(0), b(1), 0#) Is Nothing Then Err.Raise CHECK_ERR, , "CreateLine made nothing (sketch points " & Num(a(0) * 1000#, "0.###") & "," & Num(a(1) * 1000#, "0.###") & " to " & Num(b(0) * 1000#, "0.###") & "," & Num(b(1) * 1000#, "0.###") & " mm)"
End Sub

Private Sub SkArc(ByVal xc As Double, ByVal yc As Double, ByVal x1 As Double, ByVal y1 As Double, ByVal x2 As Double, ByVal y2 As Double, ByVal z As Double)
    Dim c As Variant, a As Variant, b As Variant, cross As Double, direction As Integer
    c = SkPt(xc, yc, z): a = SkPt(x1, y1, z): b = SkPt(x2, y2, z)
    cross = (a(0) - c(0)) * (b(1) - c(1)) - (a(1) - c(1)) * (b(0) - c(0))
    direction = 1
    If cross < 0 Then direction = -1
    If doc.SketchManager.CreateArc(c(0), c(1), 0#, a(0), a(1), 0#, b(0), b(1), 0#, direction) Is Nothing Then Err.Raise CHECK_ERR, , "CreateArc made nothing"
End Sub

Private Sub SkCircle(ByVal xc As Double, ByVal yc As Double, ByVal z As Double, ByVal r As Double)
    Dim c As Variant
    c = SkPt(xc, yc, z)
    If doc.SketchManager.CreateCircleByRadius(c(0), c(1), 0#, r) Is Nothing Then Err.Raise CHECK_ERR, , "CreateCircleByRadius made nothing"
End Sub

Private Sub BuildDome()
    Dim f As Object, i As Long, xs As Variant, ys As Variant
    BaseBlock 0.02
    xs = Array(0#, 0#, 0.03, -0.03)
    ys = Array(0.02, -0.02, 0#, 0#)
    doc.ClearSelection2 True
    stepLabel = currentId & ": Dome IModelDocExtension.SelectByID2"
    For i = 0 To 3
        If Not PickEdge(CDbl(xs(i)), CDbl(ys(i)), 0.02, (i > 0)) Then Err.Raise CHECK_ERR, , "top edge " & CStr(i + 1) & " not selected"
    Next i
    stepLabel = currentId & ": Dome IFeatureManager.FeatureFillet3"
    Set f = doc.FeatureManager.FeatureFillet3(swFeatureFilletUniformRadius Or swFeatureFilletPropagate, 0.01, 0#, 0#, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0)
    If f Is Nothing Then Err.Raise CHECK_ERR, , "FeatureFillet3 returned no feature (R10 top edges)"
End Sub

Private Sub SelectDomeFaces()
    ' The dome's faces seen from above (top, the four R10 fillets and the four corner blends), selected by rays straight down
    ' for ICWSetup.CreateMultiFaceFeature. Regular SolidWorks API: IModelDocExtension.SelectByRay.
    Dim xs As Variant, ys As Variant, i As Long
    xs = Array(0#, 0.025, -0.025, 0#, 0#, 0.025, -0.025, 0.025, -0.025)
    ys = Array(0#, 0#, 0#, 0.015, -0.015, 0.015, 0.015, -0.015, -0.015)
    doc.ClearSelection2 True
    stepLabel = currentId & ": SelectDomeFaces IModelDocExtension.SelectByRay"
    For i = 0 To UBound(xs)
        If Not doc.Extension.SelectByRay(xs(i), ys(i), 0.03, 0#, 0#, -1#, 0.0005, swSelFACES, (i > 0), 0, 0) Then Err.Raise CHECK_ERR, , "dome face not found at ray " & CStr(i + 1)
    Next i
End Sub

Private Function Num(ByVal value As Double, ByVal fmt As String) As String
    ' Format$ with "0.###" leaves a trailing dot on whole numbers ("16."), which is not a JSON number (field run
    ' 2026-12-01: results.json did not parse). The dot is dropped, and "-0" becomes "0".
    Dim s As String
    s = Replace(Format$(value, fmt), ",", ".")
    If Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    If s = "-0" Then s = "0"
    Num = s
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

' ---------------------------------------------------------------- SOLIDWORKS CAM, one recipe
' Every step: StepBegin names it (C02..C16), Called names each member just before it is called, StepOk / StepFail log the
' members called and the result. A failed step fails that recipe with the step named; the later steps are skipped and the
' run goes on with the next recipe. A step whose later steps do not depend on it (C06 origin, C08 post, C10 one operation,
' C11 feeds, C15/C16 parameters) fails with StepSoftFail: the recipe is failed at the end but every later step still runs.
' Optional members (a setting the recipe does not depend on) are tried under Soft: a refusal is written into the step's
' note and the step goes on. Every failure names the step, the Interface.Member called and the HRESULT.
Private Sub RunCam(ByVal id As String)
    Dim setupNo As Long, o As Variant, k As Long
    Set opObjs = New Collection
    Set opSpecs = New Collection
    CamDoc
    CamMachine
    CamStock id
    If HasTools(id) Then CamTools id
    CamFeatures id
    CamSetups id
    If Left$(id, 1) <> "P" Then CamOrigins id
    If Len(PostName(id)) > 0 Then CamPost id
    For setupNo = 1 To Setups(id)
        If Len(Ops(id, setupNo)) > 0 Then
            o = Split(Ops(id, setupNo), "|")
            For k = 0 To UBound(o)
                CamOperation id, setupNo, CStr(o(k))
            Next k
        End If
    Next setupNo
    ' Last chance (owner, 2026-12-01: the last field run tries everything): when not one of the recipe's operations could
    ' be added, SOLIDWORKS CAM's own operation plan for the whole part is made instead, so the part still gets real
    ' toolpaths; the row says so and the recipe stays failed.
    k = 0
    For setupNo = 1 To Setups(id)
        If Len(Ops(id, setupNo)) > 0 Then k = k + 1
    Next setupNo
    If opObjs.Count = 0 And k > 0 Then CamPlanFallback
    If Left$(id, 1) = "P" Then CamPairChanges id
    If opObjs.Count > 0 Then CamToolpaths
    If Len(PostName(id)) > 0 Then CamPostFile id
    CamReadback id
End Sub

Private Function RecipeSeconds() As Double
    ' Midnight-safe: Timer restarts at 0 at midnight.
    RecipeSeconds = Timer - recipeStart
    If RecipeSeconds < 0 Then RecipeSeconds = RecipeSeconds + 86400
End Function

Private Function StepBegin(ByVal stepId As String, ByVal what As String) As Boolean
    If Len(failedStep) > 0 Then Exit Function
    If RecipeSeconds() > RECIPE_BUDGET_S Then
        failedStep = stepId & " (time budget: over " & CStr(RECIPE_BUDGET_S) & " s before " & what & ")"
        AppendLog currentId, "time budget", "over " & CStr(RECIPE_BUDGET_S) & " s (" & Format$(RecipeSeconds(), "0") & " s) before CAM " & stepId & " " & what & "; recipe stopped, the run goes on"
        NoteStep stepId, "failed", what, "time budget: over " & CStr(RECIPE_BUDGET_S) & " s"
        overBudget = overBudget & IIf(Len(overBudget) > 0, ", ", "") & currentId
        Exit Function
    End If
    curStep = stepId
    curWhat = what
    curMembers = ""
    curMember = ""
    curNote = ""
    qMisses = ""
    stepLabel = currentId & ": CAM " & stepId & " " & what
    StepBegin = True
End Function

Private Sub Called(ByVal member As String)
    curMember = member
    If InStr("," & curMembers & ",", "," & member & ",") = 0 Then curMembers = curMembers & IIf(Len(curMembers) > 0, ",", "") & member
End Sub

Private Sub Soft()
    ' Under On Error Resume Next: an optional member that raised is noted (with its HRESULT) and the step goes on.
    If Err.Number <> 0 Then
        curNote = curNote & IIf(Len(curNote) > 0, "; ", "") & curMember & " refused (" & ErrText(Err.Number, Err.Description) & ")"
        Err.Clear
    End If
End Sub

Private Function FailText(ByVal n As Long, ByVal description As String) As String
    ' "at ICWDoc3.SetDocUnits: HRESULT 0x800A01B6 Object doesn't support this property or method; QueryInterface refused: ICWDoc3 0x80004002"
    FailText = "at " & IIf(Len(curMember) > 0, curMember, "(before any CAM member)") & ": " & ErrText(n, description) & _
        IIf(Len(qMisses) > 0, "; QueryInterface refused: " & qMisses, "")
End Function

Private Sub StepFail(ByVal n As Long, ByVal description As String)
    ' Called first thing in a step's error handler, with Err.Number and Err.Description.
    Dim why As String
    why = FailText(n, description)
    failedStep = curStep & " (" & curWhat & ")"
    AppendLog currentId, "CAM " & curStep, curWhat & ": failed " & why & "; called " & curMembers & IIf(Len(curNote) > 0, "; " & curNote, "")
    NoteStep curStep, "failed", curWhat, why & IIf(Len(curNote) > 0, "; " & curNote, "")
End Sub

Private Sub StepSoftFail(ByVal n As Long, ByVal description As String)
    ' As StepFail, but the later steps still run; the recipe is failed at the end with this step named.
    Dim why As String
    why = FailText(n, description)
    softFailed = softFailed & IIf(Len(softFailed) > 0, ", ", "") & curStep & " (" & curWhat & ")"
    AppendLog currentId, "CAM " & curStep, curWhat & ": failed " & why & "; called " & curMembers & IIf(Len(curNote) > 0, "; " & curNote, "") & "; the later steps still run"
    NoteStep curStep, "failed", curWhat, why & IIf(Len(curNote) > 0, "; " & curNote, "")
End Sub

Private Sub StepOk()
    AppendLog currentId, "CAM " & curStep, curWhat & ": ok; called " & curMembers & IIf(Len(curNote) > 0, "; " & curNote, "")
    NoteStep curStep, "ok", curWhat, curNote
End Sub

Private Sub StepOptionalFail(ByVal why As String)
    ' An optional step (posted program): logged and noted in the row, the recipe does not fail.
    AppendLog currentId, "CAM " & curStep, curWhat & ": not done (optional) at " & curMember & ": " & why & "; called " & curMembers
    NoteStep curStep, "not_done", curWhat, "at " & curMember & ": " & why
    rowNotes = rowNotes & IIf(Len(rowNotes) > 0, "; ", "") & curStep & " " & curWhat & ": " & why
End Sub

Private Sub NoteText(ByVal text As String)
    curNote = curNote & IIf(Len(curNote) > 0, "; ", "") & text
End Sub

Private Sub NoteStep(ByVal stepId As String, ByVal state As String, ByVal what As String, ByVal note As String)
    If Len(stepJson) > 0 Then stepJson = stepJson & ","
    stepJson = stepJson & "{""step"":" & Quote(stepId) & ",""state"":" & Quote(state) & ",""what"":" & Quote(what) & ",""members"":" & Quote(curMembers) & _
        IIf(Len(note) > 0, ",""note"":" & Quote(note), "") & "}"
End Sub

Private Function CamItems(ByVal source As Object) As Collection
    ' The objects in a CAM collection (ICWDispatchCollection: _NewEnum, Count, Item). For Each first; else Count and Item, whose
    ' index base the listing does not give, so 0-based first and 1-based when Item(0) refuses.
    Dim out As New Collection, n As Long, i As Long, first As Long, probe As Object
    Set CamItems = out
    If source Is Nothing Then Exit Function
    If ItemsByEnum(source, out) Then Exit Function
    Set out = New Collection
    Set CamItems = out
    On Error Resume Next
    n = source.Count
    If Err.Number <> 0 Or n <= 0 Then Exit Function
    Set probe = source.Item(0)
    first = IIf(Err.Number = 0 And Not probe Is Nothing, 0, 1)
    Err.Clear
    For i = first To n - 1 + first
        out.Add source.Item(i)
        Err.Clear
    Next i
End Function

Private Function ItemsByEnum(ByVal source As Object, ByVal out As Collection) As Boolean
    Dim item As Variant
    On Error GoTo Nope
    For Each item In source
        out.Add item
    Next item
    ItemsByEnum = (out.Count > 0)
    Exit Function
Nope:
    Err.Clear
End Function

Private Function NameOf(ByVal obj As Object) As String
    ' ICWObject.GetName; operations also answer ICWOperation.GetName, features ICWFeature.FeatureName.
    Dim s As String
    On Error Resume Next
    s = Q(obj, "ICWObject").GetName()
    If Len(s) = 0 Then
        Err.Clear
        s = Q(obj, "ICWOperation").GetName()
    End If
    If Len(s) = 0 Then
        Err.Clear
        s = Q(obj, "ICWFeature").FeatureName
    End If
    Err.Clear
    NameOf = s
End Function

Private Function AxisText(ByVal v As Variant) As String
    Dim lb As Long
    On Error GoTo Bad
    lb = LBound(v)
    AxisText = "[" & Num(CDbl(v(lb)), "0.0###") & "," & Num(CDbl(v(lb + 1)), "0.0###") & "," & Num(CDbl(v(lb + 2)), "0.0###") & "]"
    Exit Function
Bad:
    AxisText = ""
    Err.Clear
End Function

Private Function AxisZ(ByVal v As Variant) As Double
    On Error GoTo Bad
    AxisZ = CDbl(v(LBound(v) + 2))
    Exit Function
Bad:
    AxisZ = 0
    Err.Clear
End Function

Private Function Vec3(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' A direction or point as a SAFEARRAY of doubles (VT_ARRAY | VT_R8), the form a COM Variant argument of three numbers
    ' takes; Array() would give an array of Variants.
    Dim d(0 To 2) As Double
    d(0) = x: d(1) = y: d(2) = z
    Vec3 = d
End Function

Private Function Cu(ByVal mm As Double) As Double
    ' A length (or a feed per minute) in mm, in the CAM document's length unit (camScale, measured in C04).
    Cu = mm * camScale
End Function

Private Function InMm(ByVal camValue As Double) As Double
    InMm = camValue / camScale
End Function

Private Function NearLen(ByVal camValue As Double, ByVal wantedMm As Double) As Boolean
    ' A CAM length read back against the key in mm, within 0.01 mm.
    NearLen = (Abs(InMm(camValue) - wantedMm) < 0.01)
End Function

Private Function ScaleFrom(ByVal measured As Double) As Double
    ' CAM units per mm from a measured ratio: mm 1, cm 0.1, metre 0.001, inch 1/25.4, foot 1/304.8; 0 when none is within 1 %.
    Dim c As Variant
    For Each c In Array(1#, 0.1, 0.001, 1# / 25.4, 1# / 304.8)
        If Abs(measured - c) < c * 0.01 Then ScaleFrom = c: Exit Function
    Next c
End Function

' C02: the CAM part document and its units.
Private Sub CamDoc()
    Dim t As Long, u As Long, why As String, e As Long, w As Long, useDoc As Boolean, saved As Boolean
    If Not StepBegin("C02", "get the CAM part document, units mm") Then Exit Sub
    On Error GoTo Bad
    ' CAM works on SolidWorks' active document, so this recipe's part must be the active one.
    Called "ISldWorks.ActivateDoc3"
    why = EnsureActive()
    If Len(why) > 0 Then Err.Raise CHECK_ERR, , why
    Called "ICWApp5.IGetActiveDoc": Set cwDoc = Q(cwApp, "ICWApp5").IGetActiveDoc()
    If cwDoc Is Nothing Then
        ' A brand-new part may have no CAM data yet: rebuild CAM's view of it, then (last) save the part once and ask again.
        On Error Resume Next
        Called "ICWApp5.RebuildActiveDocForCAMData": Q(cwApp, "ICWApp5").RebuildActiveDocForCAMData
        Soft
        Called "ICWApp5.IGetActiveDoc": Set cwDoc = Q(cwApp, "ICWApp5").IGetActiveDoc()
        Soft
        If cwDoc Is Nothing Then
            Called "ICWApp5.RebuildActiveDocForCAMData2": Q(cwApp, "ICWApp5").RebuildActiveDocForCAMData2 0
            Soft
            Called "ICWApp5.IGetActiveDoc": Set cwDoc = Q(cwApp, "ICWApp5").IGetActiveDoc()
            Soft
        End If
        If cwDoc Is Nothing Then
            Called "IModelDocExtension.SaveAs": saved = doc.Extension.SaveAs(runFolder & "\" & OutName(currentId) & ".sldprt", 0, 1, Nothing, e, w)
            If saved Then
                Called "ICWApp5.IGetActiveDoc": Set cwDoc = Q(cwApp, "ICWApp5").IGetActiveDoc()
                If Not cwDoc Is Nothing Then NoteText "CAM document found after the part was saved once"
            End If
            Soft
        End If
        On Error GoTo Bad
    End If
    If cwDoc Is Nothing Then Err.Raise CHECK_ERR, , "no CAM document for the active part (ICWApp5.IGetActiveDoc gave nothing after a rebuild and a save)"
    On Error Resume Next
    Called "ICWDoc3.GetDocType": t = Q(cwDoc, "ICWDoc3").GetDocType()
    Soft
    If t <> 0 And t <> CW_DOCUMENT_PART Then NoteText "document type " & CStr(t) & " (1 = part expected)"
    ' Field run 2026-12-01: SetDocUnits / IGetDocUnits answered "Object doesn't support this action" while the API
    ' worked in metres. Both are tried and noted; the length unit is measured from the stock (C04), never assumed.
    On Error Resume Next
    Called "ICWDoc3.SetDocUnits": Q(cwDoc, "ICWDoc3").SetDocUnits CW_MM
    Soft
    u = -1
    Called "ICWDoc3.IGetDocUnits": u = Q(cwDoc, "ICWDoc3").IGetDocUnits()
    Soft
    If u >= 0 Then NoteText "document units read back as " & CStr(u) & " (0 = mm)"
    Called "ICWApp5.GetUseDocumentUnit": useDoc = Q(cwApp, "ICWApp5").GetUseDocumentUnit()
    If Err.Number = 0 Then NoteText "API lengths in document units: " & IIf(useDoc, "yes", "no")
    Soft
    StepOk
    Exit Sub
Bad:
    StepFail Err.Number, Err.Description
End Sub

' C03: machine = a mill, metric. A metric mill from the library (ICWApp5.GetMachines) when one is named so, else the default mill.
Private Sub CamMachine()
    Dim list As Collection, m As Variant, chosen As Object, nm As String, mt As Long, how As String, chosenName As String
    If Not StepBegin("C03", "machine = Mill, metric") Then Exit Sub
    On Error Resume Next
    Called "ICWApp5.GetMachines": Set list = CamItems(Q(cwApp, "ICWApp5").GetMachines(CW_MACHINE_TYPE_MILL))
    Soft
    If Not list Is Nothing Then
        For Each m In list
            Called "ICWMillMachine.Name": nm = ""
            nm = Q(m, "ICWMillMachine").Name
            Err.Clear
            If chosen Is Nothing And (InStr(LCase$(nm), "mm") > 0 Or InStr(LCase$(nm), "metric") > 0) Then
                Set chosen = m
                chosenName = nm
            End If
        Next m
        NoteText CStr(list.Count) & " mill(s) in the machine library"
    End If
    If Not chosen Is Nothing Then
        Called "ICWDoc3.SetMachine2": Q(cwDoc, "ICWDoc3").SetMachine2 chosen
        If Err.Number = 0 Then how = "library machine " & chosenName & " (ICWDoc3.SetMachine2)"
        Soft
    End If
    On Error GoTo Bad
    If Len(how) = 0 Then
        Called "ICWDoc3.SetMachine": Q(cwDoc, "ICWDoc3").SetMachine CW_MACHINE_TYPE_MILL
        how = "default mill (ICWDoc3.SetMachine CW_MACHINE_TYPE_MILL)"
    End If
    Called "ICWPartDoc2.IGetMachine": Set cwMach = Q(cwDoc, "ICWPartDoc2").IGetMachine()
    If cwMach Is Nothing Then Err.Raise CHECK_ERR, , "the part has no machine after SetMachine"
    Called "ICWMachine5.MachType": mt = Q(cwMach, "ICWMachine5").MachType
    If mt <> CW_MACHINE_TYPE_MILL Then Err.Raise CHECK_ERR, , "machine type reads " & CStr(mt) & ", not mill (1)"
    On Error Resume Next
    Called "ICWMillMachine.Name": nm = "": nm = Q(cwMach, "ICWMillMachine").Name
    Soft
    NoteText how & IIf(Len(nm) > 0, ", named " & nm, "")
    StepOk
    Exit Sub
Bad:
    StepFail Err.Number, Err.Description
End Sub

' C04: bounding-box stock, sides 2, top 1 (M01b 2), bottom 0; read back as 64 x 44 x (height + top). The read-back also
' gives the CAM length unit: the box is 60 part units + 2 offsets wide, so (width - 2 x side offset) / 60 is CAM units per mm.
Private Sub CamStock(ByVal id As String)
    Dim top As Double, ok As Boolean, wp As Object, x0 As Double, y0 As Double, z0 As Double, x1 As Double, y1 As Double, z1 As Double
    Dim ids As Variant, names As Variant, groups As Variant, groupNames As Variant, material As String, n As Long, want As Double
    Dim pass As Long, measured As Double, found As Double
    top = TopOffset(id)
    want = PartHeight(id) + top
    If Not StepBegin("C04", "stock = bounding box, side 2, top " & Trim$(Str$(top)) & ", bottom 0") Then Exit Sub
    ' The CAM length unit first, from the stock CAM already has (the part's own box, 60 wide; field run 2026-12-01 read
    ' -0.03..0.03, so metres), so the offsets below are given in the right unit the first time.
    On Error Resume Next
    Called "ICWMachine5.IGetWorkpiece": Set wp = Q(cwMach, "ICWMachine5").IGetWorkpiece()
    If Not wp Is Nothing Then
        Called "ICWMillWorkpiece.GetBoundingBoxSize": ok = Q(wp, "ICWMillWorkpiece").GetBoundingBoxSize(x0, y0, z0, x1, y1, z1)
        If ok Then
            found = ScaleFrom((x1 - x0) / 60#)
            If found = 0 Then found = ScaleFrom(((x1 - x0) - 2 * Cu(2)) / 60#)
            If found > 0 Then
                ' Field run 2026-12-01 (round 16): the stock box reads back in metres, but CreateBoundingBoxWorkPiece2 took its
                ' offsets in mm (0.002 gave 60.004 mm), and setup origins read back in mm. So inputs stay in mm (camScale 1),
                ' and only this box read-back is scaled.
                bboxScale = found
                NoteText "stock box reads in " & UnitName(found) & " (part box width " & Num(x1 - x0, "0.####") & "); inputs in mm"
            End If
        End If
    End If
    Soft
    Set wp = Nothing
    camScale = 1
    For pass = 1 To 1
        On Error Resume Next
        ok = False
        ' Offsets are named +X, +Y, +Z, -X, -Y, -Z in the listing: +Z is the top, -Z the bottom. Material "" = CAM's default.
        Called "ICWDoc3.CreateBoundingBoxWorkPiece2": ok = Q(cwDoc, "ICWDoc3").CreateBoundingBoxWorkPiece2(Cu(2), Cu(2), Cu(top), Cu(2), Cu(2), 0#, False, False, False, material, False)
        If Err.Number <> 0 Or Not ok Then
            Soft
            If Len(material) = 0 Then
                Called "ICWApp5.GetWorkpieceMaterials": n = Q(cwApp, "ICWApp5").GetWorkpieceMaterials(ids, names, groups, groupNames)
                If Err.Number = 0 And n > 0 Then material = CStr(names(LBound(names)))
                Soft
            End If
            If Len(material) > 0 Then
                Called "ICWDoc3.CreateBoundingBoxWorkPiece2": ok = Q(cwDoc, "ICWDoc3").CreateBoundingBoxWorkPiece2(Cu(2), Cu(2), Cu(top), Cu(2), Cu(2), 0#, False, False, False, material, False)
                Soft
                If ok Then NoteText "stock material " & material
            End If
        End If
        On Error GoTo Bad
        Called "ICWMachine5.IGetWorkpiece": Set wp = Q(cwMach, "ICWMachine5").IGetWorkpiece()
        If wp Is Nothing Then Err.Raise CHECK_ERR, , "the machine has no workpiece (stock)"
        If Not ok Then
            Called "ICWMillWorkpiece.DefineWorkpieceAsBoundingBox": ok = Q(wp, "ICWMillWorkpiece").DefineWorkpieceAsBoundingBox(Cu(2), Cu(2), Cu(top), Cu(2), Cu(2), 0#, False, False, False)
            If Not ok Then Err.Raise CHECK_ERR, , "both stock members returned False"
        End If
        Called "ICWMillWorkpiece.GetBoundingBoxSize": ok = Q(wp, "ICWMillWorkpiece").GetBoundingBoxSize(x0, y0, z0, x1, y1, z1)
        If Not ok Then Err.Raise CHECK_ERR, , "ICWMillWorkpiece.GetBoundingBoxSize returned False"
    Next pass
    If Not (Abs((x1 - x0) / bboxScale - 64) < 0.01 And Abs((y1 - y0) / bboxScale - 44) < 0.01 And Abs((z1 - z0) / bboxScale - want) < 0.01) Then
        ' Soft: the stock exists, so operations and toolpaths still run; the recipe is failed at the end with the sizes.
        StepSoftFail CHECK_ERR, "stock reads " & Num((x1 - x0) / bboxScale, "0.###") & " x " & Num((y1 - y0) / bboxScale, "0.###") & " x " & Num((z1 - z0) / bboxScale, "0.###") & " mm, the key is 64 x 44 x " & Trim$(Str$(want))
        Exit Sub
    End If
    NoteText "stock " & Num((x1 - x0) / bboxScale, "0.###") & " x " & Num((y1 - y0) / bboxScale, "0.###") & " x " & Num((z1 - z0) / bboxScale, "0.###") & " mm (box read in " & UnitName(bboxScale) & ")"
    StepOk
    Exit Sub
Bad:
    StepFail Err.Number, Err.Description
End Sub

Private Function UnitName(ByVal perMm As Double) As String
    Select Case True
        Case Abs(perMm - 1#) < 0.001: UnitName = "mm"
        Case Abs(perMm - 0.1) < 0.0001: UnitName = "cm"
        Case Abs(perMm - 0.001) < 0.000001: UnitName = "metres"
        Case Abs(perMm - 1# / 25.4) < 0.0001: UnitName = "inches"
        Case Abs(perMm - 1# / 304.8) < 0.00001: UnitName = "feet"
        Case Else: UnitName = Num(perMm, "0.######") & " per mm"
    End Select
End Function

' C07: the tools, T1 flat end mill, T2 ball end mill, T3 drill (and T4 chamfer mill for M12a), added to the machine's tool crib.
Private Sub CamTools(ByVal id As String)
    Dim n As Long, last As Long
    If Not StepBegin("C07", "tools T1 flat 6 x 3 flutes, T2 ball 6 x 2 flutes, T3 drill 6 x 118" & IIf(id = "M12a", ", T4 chamfer mill 6 x 90", "")) Then Exit Sub
    On Error GoTo Bad
    Called "ICWMachine5.IGetToolcrib": Set cwCrib = Q(cwMach, "ICWMachine5").IGetToolcrib()
    If cwCrib Is Nothing Then Err.Raise CHECK_ERR, , "the machine has no tool crib"
    last = IIf(id = "M12a", 4, 3)
    For n = 1 To last
        Set cwTool(n) = NewTool(n)
        If cwTool(n) Is Nothing Then Err.Raise CHECK_ERR, , "tool " & CStr(n) & " could not be added"
        ConfigureTool n
    Next n
    StepOk
    Exit Sub
Bad:
    StepFail Err.Number, Err.Description
End Sub

Private Function NewTool(ByVal n As Long) As Object
    ' ICWToolcrib4.AddNewTool takes CWToolType_e; ICWToolcrib4.AddNewTool3 takes CWDBToolType_e. The first that answers is used.
    Dim t As Object, kindA As Long, kindB As Long
    Select Case n
        Case 1: kindA = CW_TOOL_MILL: kindB = CW_DB_TOOL_TYPE_FLAT_MILL
        Case 2: kindA = CW_TOOL_MILL: kindB = CW_DB_TOOL_TYPE_BALL_MILL
        Case 3: kindA = CW_TOOL_DRILL: kindB = CW_DB_TOOL_TYPE_DRILL
        Case Else: kindA = CW_TOOL_COUNTERSINK: kindB = CW_DB_TOOL_TYPE_COUNTER_SINK
    End Select
    On Error Resume Next
    Called "ICWToolcrib4.AddNewTool": Set t = Q(cwCrib, "ICWToolcrib4").AddNewTool(kindA)
    If t Is Nothing Then
        Soft
        Called "ICWToolcrib4.AddNewTool3": Set t = Q(cwCrib, "ICWToolcrib4").AddNewTool3(kindB)
        Soft
        If Not t Is Nothing Then NoteText "T" & CStr(n) & " by ICWToolcrib4.AddNewTool3"
    End If
    Err.Clear
    Set NewTool = t
End Function

Private Sub ConfigureTool(ByVal n As Long)
    ' Raises when a value the answer key needs (diameter, flutes or tip angle, station) cannot be set; lengths are optional.
    ' Lengths go through Cu (the CAM length unit from C04); angles are degrees.
    Dim t As Object, d As Double, why As String
    Set t = cwTool(n)
    Called "ICWTool.StnNo": Q(t, "ICWTool").StnNo = n
    If n <= 2 Then
        Called "ICWMillTool.MillToolType": Q(t, "ICWMillTool").MillToolType = IIf(n = 1, CW_FLAT_END_MILLS, CW_BALL_END_MILLS)
        Called "ICWTool.CutDiameter": Q(t, "ICWTool").CutDiameter = Cu(6)
        Called "ICWMillTool.NoOfFlutes": Q(t, "ICWMillTool").NoOfFlutes = IIf(n = 1, 3, 2)
        On Error Resume Next
        Called "ICWMillTool.EndRadius": Q(t, "ICWMillTool").EndRadius = IIf(n = 1, 0#, Cu(3))
        Soft
        Called "ICWMillTool.EffCutlength": Q(t, "ICWMillTool").EffCutlength = Cu(15)
        Soft
        Called "ICWMillTool.ShoulderLength": Q(t, "ICWMillTool").ShoulderLength = Cu(20)
        Soft
        Called "ICWMillTool.OverallLen": Q(t, "ICWMillTool").OverallLen = Cu(50)
        Soft
        Called "ICWMillTool.ShankDia": Q(t, "ICWMillTool").ShankDia = Cu(6)
        Soft
        Called "ICWTool.Protrusion": Q(t, "ICWTool").Protrusion = Cu(25)
        Soft
    ElseIf n = 3 Then
        On Error Resume Next
        Called "ICWDrillTool.CutDia": Q(t, "ICWDrillTool").CutDia = Cu(6)
        If Err.Number <> 0 Then
            Soft
            Called "ICWTool.CutDiameter": Q(t, "ICWTool").CutDiameter = Cu(6)
        End If
        If Err.Number = 0 Then
            Called "ICWDrillTool.TipAngle": Q(t, "ICWDrillTool").TipAngle = 118#
        End If
        If Err.Number <> 0 Then
            why = curMember & ": " & ErrText(Err.Number, Err.Description)
            On Error GoTo 0
            Err.Raise CHECK_ERR, , "T3 " & why
        End If
        Called "ICWDrillTool.EffectiveLength": Q(t, "ICWDrillTool").EffectiveLength = Cu(30)
        Soft
        Called "ICWDrillTool.TotalLength": Q(t, "ICWDrillTool").TotalLength = Cu(60)
        Soft
        Called "ICWDrillTool.ShankDia": Q(t, "ICWDrillTool").ShankDia = Cu(6)
        Soft
        Called "ICWTool.Protrusion": Q(t, "ICWTool").Protrusion = Cu(40)
        Soft
    Else
        Called "ICWTool.CutDiameter": Q(t, "ICWTool").CutDiameter = Cu(6)
        Called "ICWCounterSinkTool2.CsinkAngle": Q(t, "ICWCounterSinkTool2").CsinkAngle = 90#
        On Error Resume Next
        Called "ICWCounterSinkTool2.ShankDia": Q(t, "ICWCounterSinkTool2").ShankDia = Cu(6)
        Soft
    End If
    On Error Resume Next
    Called "ICWTool.Comment": Q(t, "ICWTool").Comment = "T" & CStr(n) & " CAM fixtures"
    Soft
    Called "ICWTool.CutDiameter": d = 0: d = Q(t, "ICWTool").CutDiameter
    Soft
    If d <> 0 And Not NearLen(d, 6) Then NoteText "T" & CStr(n) & " diameter reads " & Num(d, "0.####")
End Sub

' C09: feature recognition (Extract Machinable Features), plus the features the recipe needs that it does not make.
Private Sub CamFeatures(ByVal id As String)
    Dim setupsNow As Collection, s As Variant, best As Object, needs As String, k As Variant, count As Long, emf As Long, score As Long, top As Long
    Dim made As Object
    If Not StepBegin("C09", "extract machinable features" & IIf(Kind(id) = "dome", ", multi-surface feature on the dome", "")) Then Exit Sub
    needs = NeededFeatures(id)
    On Error Resume Next
    For Each k In Array(CW_EMF_FEAT_TYPE_HOLES, CW_EMF_FEAT_TYPE_NON_HOLES, CW_EMF_FEAT_TYPE_PART_PERIMETER, CW_EMF_FEAT_TYPE_FACE)
        Called "ICWDoc3.SetEMFFeatTypeOptions": Q(cwDoc, "ICWDoc3").SetEMFFeatTypeOptions CLng(k), True
        Soft
    Next k
    emf = -1
    Called "ICWDoc3.ExtractMachinableFeatures": emf = Q(cwDoc, "ICWDoc3").ExtractMachinableFeatures()
    Soft
    NoteText "ICWDoc3.ExtractMachinableFeatures returned " & CStr(emf)
    Called "ICWMachine5.IGetEnumSetups": Set setupsNow = CamItems(Q(cwMach, "ICWMachine5").IGetEnumSetups())
    Soft
    If setupsNow Is Nothing Then Set setupsNow = New Collection
    If setupsNow.Count = 0 Then
        ' The document route gave no part setup: the application's Extract Machinable Features on the active document.
        Called "ICWApp5.ActiveDocEMF": Q(cwApp, "ICWApp5").ActiveDocEMF
        Soft
        Called "ICWMachine5.IGetEnumSetups": Set setupsNow = CamItems(Q(cwMach, "ICWMachine5").IGetEnumSetups())
        Soft
        If setupsNow Is Nothing Then Set setupsNow = New Collection
        NoteText "after ICWApp5.ActiveDocEMF: " & CStr(setupsNow.Count) & " part setup(s)"
    End If
    On Error GoTo Bad
    ' Setup1 is the part setup that holds the most of the features the recipe needs, the pocket counting as one more
    ' (the pocket is machined from the top); on a tie the first one.
    top = -1
    For Each s In setupsNow
        score = 0
        For Each k In Split(needs & ",pocket", ",")
            If Len(k) > 0 Then
                If FindFeatures(s, CStr(k)).Count > 0 Then score = score + 1
            End If
        Next k
        If score > top Then
            top = score
            Set best = s
        End If
    Next s
    If best Is Nothing Then
        ' Nothing recognised (the dome may give no 2.5-axis feature): a part setup with direction (0,0,1); the read-back
        ' logs the axis CAM gives it.
        Called "ICWMillMachine.InsertMillSetup2": Set best = Q(cwMach, "ICWMillMachine").InsertMillSetup2(Vec3(0#, 0#, 1#), False, True, Nothing)
        NoteText "no part setup from Extract Machinable Features; inserted one with direction (0,0,1)"
        If Not best Is Nothing And Len(needs) > 0 And InStr(needs, "multisurface") = 0 Then
            ' Recognise into this setup directly (ICWSetup.RecognizeFeatures, then the hole recognition).
            On Error Resume Next
            Called "ICWSetup.RecognizeFeatures": NoteText "ICWSetup.RecognizeFeatures " & CStr(Q(best, "ICWSetup").RecognizeFeatures())
            Soft
            Called "ICWSetup.RecognizeHoleFeatures": NoteText "ICWSetup.RecognizeHoleFeatures " & CStr(Q(best, "ICWSetup").RecognizeHoleFeatures())
            Soft
            On Error GoTo Bad
        End If
    End If
    If best Is Nothing Then Err.Raise CHECK_ERR, , "no part setup"
    Set cwSetup(1) = best
    ' Other part setups Extract Machinable Features made are removed, so the file holds the recipe's setups only.
    On Error Resume Next
    For Each s In setupsNow
        If Not s Is best Then
            Called "ICWMachine5.DeleteFeatureSetup": Q(cwMach, "ICWMachine5").DeleteFeatureSetup s, False
            Soft
        End If
    Next s
    ' The axis is needed only to flip Setup2 (C05 fails M10a if it could not be read) and for the read-back.
    Called "ICWBaseSetup.Axis": axisOne = Empty: axisOne = Q(cwSetup(1), "ICWBaseSetup").Axis
    Soft
    On Error GoTo Bad
    If InStr(needs, "perimeter") > 0 And FindFeatures(cwSetup(1), "perimeter").Count = 0 Then
        Called "ICWSetup.InsertPerimeterFeature": Set made = Q(cwSetup(1), "ICWSetup").InsertPerimeterFeature(CW_PERIMETER_FEATURE_BOSS_TYPE)
        NoteText "part perimeter feature inserted (ICWSetup.InsertPerimeterFeature" & IIf(made Is Nothing, " returned nothing", "") & ")"
    End If
    If InStr(needs, "multisurface") > 0 And FindFeatures(cwSetup(1), "multisurface").Count = 0 Then
        SelectDomeFaces
        Called "ICWSetup.CreateMultiFaceFeature": Q(cwSetup(1), "ICWSetup").CreateMultiFaceFeature
        doc.ClearSelection2 True
    End If
    For Each k In Split(needs, ",")
        If Len(k) > 0 Then
            count = FindFeatures(cwSetup(1), CStr(k)).Count
            If count = 0 Then Err.Raise CHECK_ERR, , "no " & k & " feature in Setup1 (features seen: " & FeatureNames(cwSetup(1)) & ")"
            NoteText CStr(count) & " " & k & " feature(s)"
        End If
    Next k
    NoteText "Setup1 axis " & AxisText(axisOne)
    StepOk
    Exit Sub
Bad:
    StepFail Err.Number, Err.Description
End Sub

Private Function NeededFeatures(ByVal id As String) As String
    Dim s As String, o As Variant, k As Long, setupNo As Long
    For setupNo = 1 To 1
        If Len(Ops(id, setupNo)) > 0 Then
            o = Split(Ops(id, setupNo), "|")
            For k = 0 To UBound(o)
                s = s & "," & FeatureFor(CStr(Split(o(k), ";")(0)))
            Next k
        End If
    Next setupNo
    NeededFeatures = Mid$(s, 2)
End Function

Private Function FeatureFor(ByVal opKind As String) As String
    Select Case opKind
        Case "face": FeatureFor = "face"
        Case "pocket", "adaptive2d": FeatureFor = "pocket"
        Case "contour", "chamfer": FeatureFor = "perimeter"
        Case "drill": FeatureFor = "hole"
        Case Else: FeatureFor = "multisurface"
    End Select
End Function

Private Function SetupFeatures(ByVal s As Object) As Collection
    On Error Resume Next
    Called "ICWBaseSetup.IGetEnumFeatures"
    Set SetupFeatures = CamItems(Q(s, "ICWBaseSetup").IGetEnumFeatures())
    If SetupFeatures Is Nothing Then Set SetupFeatures = New Collection
    Err.Clear
End Function

Private Function FindFeatures(ByVal s As Object, ByVal wanted As String) As Collection
    Dim out As New Collection, f As Variant
    For Each f In SetupFeatures(s)
        If FeatKind(f) = wanted Then out.Add f
    Next f
    Set FindFeatures = out
End Function

Private Function FeatureNames(ByVal s As Object) As String
    Dim f As Variant, t As String
    For Each f In SetupFeatures(s)
        t = t & IIf(Len(t) > 0, ", ", "") & NameOf(f) & " (" & FeatKind(f) & ")"
    Next f
    FeatureNames = IIf(Len(t) > 0, t, "none")
End Function

Private Function FeatKind(ByVal f As Object) As String
    ' ICWMillFeature.IsPartPerimeterFeature, then ICWMillFeature.VolumeType (CWVolumeType_e), then the feature's name.
    Dim perimeter As Boolean, vt As Long, nm As String
    On Error Resume Next
    perimeter = False
    perimeter = Q(f, "ICWMillFeature").IsPartPerimeterFeature()
    Err.Clear
    vt = -1
    vt = Q(f, "ICWMillFeature").VolumeType
    Err.Clear
    nm = LCase$(NameOf(f))
    If perimeter Or InStr(nm, "perimeter") > 0 Then
        FeatKind = "perimeter"
    ElseIf vt = 1 Or vt = 9 Or vt = 10 Or vt = 11 Or InStr(nm, "hole") > 0 Then
        FeatKind = "hole"
    ElseIf vt = 2 Or InStr(nm, "pocket") > 0 Then
        FeatKind = "pocket"
    ElseIf vt = 12 Or vt = 8 Or InStr(nm, "multi") > 0 Then
        FeatKind = "multisurface"
    ElseIf vt = 5 Or InStr(nm, "face") > 0 Then
        FeatKind = "face"
    Else
        FeatKind = "other"
    End If
End Function

' C05: the mill setups (operation setups) Setup1 and, for M10a, the flipped Setup2.
Private Sub CamSetups(ByVal id As String)
    Dim n As Long, dirTwo As Variant, os As Variant, oss As Collection, nm As String, opNames As Collection, op As Variant, lb As Long, made As Boolean
    If Not StepBegin("C05", "mill setup" & IIf(Setups(id) = 2, "s Setup1 and Setup2 (flipped, face feature)", " Setup1")) Then Exit Sub
    On Error GoTo Bad
    If Setups(id) = 2 Then
        ' Setup2 looks along the opposite of Setup1's axis (read in C09), so the sign convention of the axis does not matter.
        If IsEmpty(axisOne) Then Err.Raise CHECK_ERR, , "Setup1's axis could not be read, so the flipped direction is unknown"
        lb = LBound(axisOne)
        dirTwo = Vec3(-CDbl(axisOne(lb)), -CDbl(axisOne(lb + 1)), -CDbl(axisOne(lb + 2)))
        On Error Resume Next
        Called "ICWMillMachine.InsertMillSetup2": Set cwSetup(2) = Q(cwMach, "ICWMillMachine").InsertMillSetup2(dirTwo, True, True, Nothing)
        If cwSetup(2) Is Nothing Then
            Soft
            Called "ICWMillMachine.InsertMillSetup": Set cwSetup(2) = Q(cwMach, "ICWMillMachine").InsertMillSetup(dirTwo, Vec3(0#, 0#, 0#), True, Nothing)
        End If
        On Error GoTo Bad
        If cwSetup(2) Is Nothing Then Err.Raise CHECK_ERR, , "the flipped part setup was refused"
        Called "ICWBaseSetup.Axis"
        If AxisZ(Q(cwSetup(2), "ICWBaseSetup").Axis) * AxisZ(axisOne) >= 0 Then Err.Raise CHECK_ERR, , "Setup2 axis " & AxisText(Q(cwSetup(2), "ICWBaseSetup").Axis) & " is not opposite Setup1 " & AxisText(axisOne)
        If FindFeatures(cwSetup(2), "face").Count = 0 Then Err.Raise CHECK_ERR, , "no face feature in Setup2 (features seen: " & FeatureNames(cwSetup(2)) & ")"
    End If
    ' Route 1: ICWMillMachine.InsertMillOpSetup per part setup. Route 2: ICWApp5.ActiveDocGOP makes them, and the operations it
    ' also makes are deleted, because each recipe adds exactly its own operations in C10.
    On Error Resume Next
    made = True
    For n = 1 To Setups(id)
        Called "ICWMillMachine.InsertMillOpSetup": Set cwOpSetup(n) = Q(cwMach, "ICWMillMachine").InsertMillOpSetup(cwSetup(n))
        If cwOpSetup(n) Is Nothing Then made = False
        Soft
    Next n
    On Error GoTo Bad
    If Not made Then
        Called "ICWApp5.ActiveDocGOP": Q(cwApp, "ICWApp5").ActiveDocGOP CW_GOP_REGENERATE
        Called "ICWMachine5.IGetEnumOpSetups": Set oss = CamItems(Q(cwMach, "ICWMachine5").IGetEnumOpSetups())
        Set opNames = New Collection
        For Each os In oss
            Called "ICWBaseOpSetup.IGetEnumOperations"
            AddOpNames opNames, os
        Next os
        For n = 1 To Setups(id)
            Called "ICWBaseSetup.IGetEnumOperations"
            AddOpNames opNames, cwSetup(n)
        Next n
        For Each op In opNames
            Called "ICWMachine5.DeleteOperationByName": Q(cwMach, "ICWMachine5").DeleteOperationByName CStr(op), False
        Next op
        For Each os In oss
            Called "ICWBaseOpSetup.Axis"
            n = 1
            If Setups(id) = 2 Then
                If AxisZ(Q(os, "ICWBaseOpSetup").Axis) * AxisZ(axisOne) < 0 Then n = 2
            End If
            If cwOpSetup(n) Is Nothing Then
                Set cwOpSetup(n) = os
            Else
                Called "ICWMachine5.DeleteOperationSetup": Q(cwMach, "ICWMachine5").DeleteOperationSetup os, False
            End If
        Next os
        NoteText "mill setups made by ICWApp5.ActiveDocGOP; its " & CStr(opNames.Count) & " operation(s) deleted"
    End If
    For n = 1 To Setups(id)
        If cwOpSetup(n) Is Nothing Then Err.Raise CHECK_ERR, , "no mill setup for part setup " & CStr(n)
        On Error Resume Next
        Called "ICWBaseOpSetup.OpSetupName": Q(cwOpSetup(n), "ICWBaseOpSetup").OpSetupName = "Setup" & CStr(n)
        If Err.Number <> 0 Then
            Err.Clear
            Called "ICWBaseOpSetup.SetSetupName": Q(cwOpSetup(n), "ICWBaseOpSetup").SetSetupName "Setup" & CStr(n)
        End If
        Soft
        Called "ICWBaseOpSetup.GetSetupName": nm = Q(cwOpSetup(n), "ICWBaseOpSetup").GetSetupName()
        Soft
        On Error GoTo Bad
        If Len(nm) > 0 And nm <> "Setup" & CStr(n) Then NoteText "mill setup " & CStr(n) & " is named " & nm
    Next n
    StepOk
    Exit Sub
Bad:
    StepFail Err.Number, Err.Description
End Sub

' C06: origin of each mill setup (and the approach, which comes from the part setup's direction in C05/C09).
Private Sub CamOrigins(ByVal id As String)
    Dim n As Long, want As Variant, tries As Variant, t As Long, x As Double, y As Double, z As Double, hit As Long, seen As String, corner As Boolean
    If Not StepBegin("C06", "setup origin " & OriginName(id) & " at " & OriginXyz(id) & IIf(Setups(id) = 2, "; Setup2 stock bottom face centre 0,0,0", "")) Then Exit Sub
    On Error GoTo Bad
    For n = 1 To Setups(id)
        If n = 1 Then want = Split(OriginXyz(id), ",") Else want = Array("0", "0", "0")
        tries = OriginTries(id, n)
        corner = (n = 1 And OriginName(id) <> "stock top face centre")
        hit = -1
        seen = ""
        For t = 0 To UBound(tries)
            On Error Resume Next
            Err.Clear
            ApplyOrigin n, CStr(tries(t))
            If Err.Number = 0 Then
                Called "ICWBaseOpSetup.GetSetupOriginInFCSSpace": Q(cwOpSetup(n), "ICWBaseOpSetup").GetSetupOriginInFCSSpace x, y, z
                If Err.Number <> 0 Then
                    ' The mill setup object may answer only ICWOpSetup3, whose reference position is the second read-back.
                    Err.Clear
                    Called "ICWOpSetup3.GetReferencePosition": Q(cwOpSetup(n), "ICWOpSetup3").GetReferencePosition x, y, z
                End If
                If Err.Number = 0 Then
                    seen = seen & IIf(Len(seen) > 0, "; ", "") & tries(t) & " reads " & Num(x, "0.###") & "," & Num(y, "0.###") & "," & Num(z, "0.###")
                    If NearLen(x, Val(want(0))) And NearLen(y, Val(want(1))) And NearLen(z, Val(want(2))) Then hit = t
                Else
                    seen = seen & IIf(Len(seen) > 0, "; ", "") & tries(t) & " set, read-back refused (" & curMember & " " & ErrText(Err.Number, Err.Description) & ")"
                End If
            Else
                seen = seen & IIf(Len(seen) > 0, "; ", "") & tries(t) & " refused (" & curMember & " " & ErrText(Err.Number, Err.Description) & ")"
            End If
            Err.Clear
            On Error GoTo Bad
            If hit >= 0 Then Exit For
        Next t
        If hit < 0 And corner Then
            ' The first corner CAM took is kept, so the later steps run on a defined origin; the recipe still fails.
            ApplyOrigin n, CStr(tries(0))
            Err.Raise CHECK_ERR, , "no corner candidate read back at " & OriginXyz(id) & " (" & seen & "); kept " & tries(0)
        End If
        If hit < 0 Then
            ' A centre named by the enum is settled; the first candidate that CAM took is kept and the read-back is reported.
            ApplyOrigin n, CStr(tries(0))
            NoteText "Setup" & CStr(n) & " origin by name, read-back did not match the key (" & seen & ")"
        Else
            NoteText "Setup" & CStr(n) & " origin " & tries(hit) & " (" & seen & ")"
        End If
    Next n
    StepOk
    Exit Sub
Bad:
    StepSoftFail Err.Number, Err.Description
End Sub

Private Sub AddOpNames(ByVal names As Collection, ByVal owner As Object)
    ' The operation names under a mill setup (ICWBaseOpSetup.IGetEnumOperations) or a part setup
    ' (ICWBaseSetup.IGetEnumOperations), each name once.
    Dim ops As Collection, op As Variant, nm As String, known As Variant, dup As Boolean
    On Error Resume Next
    Set ops = Nothing
    Set ops = CamItems(Q(owner, "ICWBaseOpSetup").IGetEnumOperations())
    If ops Is Nothing Then Set ops = New Collection
    If ops.Count = 0 Then
        ' CamItems gives an empty collection, never Nothing, when the mill-setup view did not answer: the part-setup view.
        Err.Clear
        Set ops = CamItems(Q(owner, "ICWBaseSetup").IGetEnumOperations())
    End If
    Err.Clear
    If ops Is Nothing Then Exit Sub
    For Each op In ops
        nm = NameOf(op)
        dup = False
        For Each known In names
            If known = nm Then dup = True
        Next known
        If Len(nm) > 0 And Not dup Then names.Add nm
    Next op
    Err.Clear
End Sub

Private Function OriginTries(ByVal id As String, ByVal setupNo As Long) As Variant
    ' "centre:<CWOpSetupOriginType_e>" or "vertex:<CW_WORKPIECE_VERTEX_e>". Corner names read the stock from the top view
    ' (top-left = back-left); the listing does not settle that, so the Y-mirrored vertex is the second candidate.
    If setupNo = 2 Then
        OriginTries = Array("centre:" & CW_OPSETUP_ORIGIN_BOTTOM_CENTRE, "vertex:" & CW_WP_VERTEX_BOTTOM_CENTER)
        Exit Function
    End If
    Select Case id
        Case "M01c": OriginTries = Array("vertex:" & CW_WP_VERTEX_TOP_BOTTOMLEFT, "vertex:" & CW_WP_VERTEX_TOP_TOPLEFT)
        Case "M01d": OriginTries = Array("vertex:" & CW_WP_VERTEX_TOP_TOPRIGHT, "vertex:" & CW_WP_VERTEX_TOP_BOTTOMRIGHT)
        Case "M01e": OriginTries = Array("vertex:" & CW_WP_VERTEX_BOT_BOTTOMLEFT, "vertex:" & CW_WP_VERTEX_BOT_TOPLEFT)
        Case "M01f": OriginTries = Array("vertex:" & CW_WP_VERTEX_TOP_BOTTOMRIGHT, "vertex:" & CW_WP_VERTEX_TOP_TOPRIGHT)
        Case Else: OriginTries = Array("centre:" & CW_OPSETUP_ORIGIN_TOP_CENTRE, "vertex:" & CW_WP_VERTEX_TOP_CENTER)
    End Select
End Function

Private Sub ApplyOrigin(ByVal setupNo As Long, ByVal how As String)
    ' Raises when CAM refuses; the caller reads the origin back.
    Dim v As Long
    v = CLng(Mid$(how, InStr(how, ":") + 1))
    If Left$(how, 6) = "centre" Then
        Called "ICWOpSetup3.SetMillSetUpOrigin": Q(cwOpSetup(setupNo), "ICWOpSetup3").SetMillSetUpOrigin v, "", 0#, 0#, 0#
    Else
        Called "ICWOpSetup3.SetMillSetUpOrigin": Q(cwOpSetup(setupNo), "ICWOpSetup3").SetMillSetUpOrigin CW_OPSETUP_ORIGIN_WORKPIECE_CORNER, "", 0#, 0#, 0#
        Called "ICWOpSetup3.SetWorkpieceCornerAsOrigin": Q(cwOpSetup(setupNo), "ICWOpSetup3").SetWorkpieceCornerAsOrigin v
    End If
End Sub

' C08: the post processor (M11a Fanuc, M11b Haas), chosen by name from the machine's own list.
Private Sub CamPost(ByVal id As String)
    Dim list As Variant, i As Long, nm As String, chosen As String, got As String, word As String, all As String, setOk As Boolean
    word = LCase$(PostName(id))
    If Not StepBegin("C08", "post processor " & PostName(id)) Then Exit Sub
    On Error GoTo Bad
    Called "ICWMachine5.GetPostProcessorList": list = Q(cwMach, "ICWMachine5").GetPostProcessorList(False)
    If IsArray(list) Then
        For i = LBound(list) To UBound(list)
            nm = CStr(list(i))
            all = all & IIf(Len(all) > 0, ", ", "") & nm
            If Len(chosen) = 0 And InStr(LCase$(nm), word) > 0 Then chosen = nm
        Next i
    End If
    If Len(chosen) = 0 Then
        ' Owner (2026-12-01): a real post beats a failure. With no Fanuc/Haas post installed, the 3-axis tutorial post that
        ' ships with SOLIDWORKS CAM is used and recorded as what it is, never as Fanuc/Haas.
        If IsArray(list) Then
            For i = LBound(list) To UBound(list)
                If Len(chosen) = 0 And InStr(LCase$(CStr(list(i))), "m3axis") > 0 Then chosen = CStr(list(i))
            Next i
            If Len(chosen) = 0 And UBound(list) >= LBound(list) Then chosen = CStr(list(LBound(list)))
        End If
        If Len(chosen) = 0 Then Err.Raise CHECK_ERR, , "no post processor installed (list: empty)"
        word = LCase$(chosen)
        rowNotes = rowNotes & IIf(Len(rowNotes) > 0, "; ", "") & "post: " & chosen & "; " & PostName(id) & " not installed"
        NoteText "substitute post " & chosen & " (" & PostName(id) & " not installed; posts: " & all & ")"
    End If
    On Error Resume Next
    setOk = False
    Called "ICWMachine5.SetController2": setOk = Q(cwMach, "ICWMachine5").SetController2(False, chosen, "")
    If Err.Number <> 0 Or Not setOk Then
        If Err.Number = 0 Then NoteText "ICWMachine5.SetController2 returned False"
        Soft
        Called "ICWMachine5.SetController": Q(cwMach, "ICWMachine5").SetController chosen, ""
        Soft
    End If
    On Error GoTo Bad
    Called "ICWMachine5.GetController": got = Q(cwMach, "ICWMachine5").GetController()
    If InStr(LCase$(got), word) = 0 Then Err.Raise CHECK_ERR, , "the machine's post reads " & got & " after choosing " & chosen
    NoteText "post " & got
    StepOk
    Exit Sub
Bad:
    ' The operations and toolpaths do not depend on the post: they still run, and the recipe fails at the end.
    StepSoftFail Err.Number, Err.Description
End Sub

' C10 (operation with its tool), C11 (spindle speed and feed), C15 / C16 (the recipe's own parameters) for one operation.
Private Sub CamOperation(ByVal id As String, ByVal setupNo As Long, ByVal spec As String)
    Dim f As Variant, op As Object, feats As Collection, toolNo As Long
    f = Split(spec, ";")
    toolNo = CLng(f(1))
    If Not StepBegin("C10", CStr(f(0)) & " in Setup" & CStr(setupNo) & " with T" & CStr(toolNo)) Then Exit Sub
    On Error GoTo Bad
    If setupNo = 2 Then Set feats = FindFeatures(cwSetup(2), "face") Else Set feats = FindFeatures(cwSetup(1), FeatureFor(CStr(f(0))))
    If feats.Count = 0 Then Err.Raise CHECK_ERR, , "no " & FeatureFor(CStr(f(0))) & " feature for the operation"
    Set op = InsertOp(cwOpSetup(setupNo), CStr(f(0)), feats, cwTool(toolNo))
    If op Is Nothing Then Err.Raise CHECK_ERR, , "no operation type candidate gave a " & OpWord(CStr(f(0))) & " operation (" & curNote & ")"
    opObjs.Add op
    opSpecs.Add CStr(setupNo) & ";" & spec
    StepOk
    CamFeeds op, f
    CamDetail op, f, feats
    Exit Sub
Bad:
    ' One operation that could not be made: the recipe's other operations and the toolpaths still run.
    StepSoftFail Err.Number, Err.Description
End Sub

Private Function OpTypes(ByVal opKind As String) As Variant
    ' (CWOperationTypes_e value, CWOperationsCatalog value): the listing does not say which enum InsertOperation's eOpernType
    ' takes, so both are tried and the operation's name tells which one CAM understood.
    Select Case opKind
        Case "face": OpTypes = Array(1, 20)
        Case "pocket", "adaptive2d": OpTypes = Array(8, 0)
        Case "contour", "chamfer": OpTypes = Array(9, 1)
        Case "drill": OpTypes = Array(0, 2)
        Case "adaptive3d": OpTypes = Array(14, 12)
        Case "parallel": OpTypes = Array(15, 14)
        Case Else: OpTypes = Array(17, 16)
    End Select
End Function

Private Function OpWord(ByVal opKind As String) As String
    ' The word the SOLIDWORKS CAM operation name carries (Face Mill1, Rough Mill1, Contour Mill1, Drill1, Area Clearance1, ...).
    Select Case opKind
        Case "face": OpWord = "face"
        Case "pocket", "adaptive2d": OpWord = "rough"
        Case "contour", "chamfer": OpWord = "contour"
        Case "drill": OpWord = "drill"
        Case "adaptive3d": OpWord = "clearance"
        Case "parallel": OpWord = "pattern"
        Case Else: OpWord = "stepover"
    End Select
End Function

Private Function TryInsert(ByVal opSetup As Object, ByVal feats As Collection, ByVal typeVal As Long, ByVal route As Long, ByVal tool As Object) As Object
    ' One way of adding an operation of one type on the features (field run 2026-12-01: InsertOperation with a Variant
    ' array of features gave nothing, so the feature set is also passed as an Object array and as one feature):
    ' 1 ICWOpSetup3.InsertOperationWithTool2, 2 InsertOperation (Variant array), 3 InsertOperation (Object array),
    ' 4 InsertOperation (one feature), 5 ICWOpSetup3.InsertOperation2 with the TechDB's default operation id,
    ' 6 ICWFeature.InsertOperation on the first feature.
    Dim fv() As Variant, fo() As Object, i As Long, defs As Variant, defId As Long
    ReDim fv(0 To feats.Count - 1)
    ReDim fo(0 To feats.Count - 1)
    For i = 1 To feats.Count
        Set fv(i - 1) = feats(i)
        Set fo(i - 1) = feats(i)
    Next i
    Select Case route
        Case 1
            If tool Is Nothing Then Exit Function
            Called "ICWOpSetup3.InsertOperationWithTool2": Set TryInsert = Q(opSetup, "ICWOpSetup3").InsertOperationWithTool2(typeVal, Nothing, tool, fv, True)
        Case 2: Called "ICWOpSetup3.InsertOperation": Set TryInsert = Q(opSetup, "ICWOpSetup3").InsertOperation(typeVal, Nothing, fv)
        Case 3: Called "ICWOpSetup3.InsertOperation": Set TryInsert = Q(opSetup, "ICWOpSetup3").InsertOperation(typeVal, Nothing, fo)
        Case 4: Called "ICWOpSetup3.InsertOperation": Set TryInsert = Q(opSetup, "ICWOpSetup3").InsertOperation(typeVal, Nothing, feats(1))
        Case 5
            Called "ICWOpSetup3.IGetAllDefaultOperations": defs = Q(opSetup, "ICWOpSetup3").IGetAllDefaultOperations(typeVal)
            defId = 0
            If IsArray(defs) Then
                If UBound(defs) >= LBound(defs) Then
                    Called "ICWOpSetup3.GetTdbIdForDefaultOperation": defId = Q(opSetup, "ICWOpSetup3").GetTdbIdForDefaultOperation(typeVal, CStr(defs(LBound(defs))))
                End If
            End If
            Called "ICWOpSetup3.InsertOperation2": Set TryInsert = Q(opSetup, "ICWOpSetup3").InsertOperation2(typeVal, defId, Nothing, fo)
        Case 6: Called "ICWFeature.InsertOperation": Set TryInsert = Q(feats(1), "ICWFeature").InsertOperation(typeVal, Nothing)
    End Select
End Function

Private Function InsertOp(ByVal opSetup As Object, ByVal opKind As String, ByVal feats As Collection, ByVal tool As Object) As Object
    ' First the feature's own operation plan (ICWFeature.GenerateOpPlan: what Generate Operation Plan on that feature does by
    ' hand), keeping the planned operation of the wanted kind and deleting the rest. Only then every type candidate by every
    ' TryInsert route (field run 2026-12-01: InsertOperation crashed SolidWorks), each behind the crash guard. An operation
    ' whose name does not carry the expected word is deleted again. The tool is then set and read back.
    Dim types As Variant, t As Long, r As Long, op As Object, nm As String, tried As String
    Dim planned As Collection, p As Variant
    ' Field runs 2026-12-01 (rounds 12, 14, 16, 17, 18): every way of adding one operation crashed SOLIDWORKS CAM 2026 SP2
    ' (InsertOperation by every route, InsertOperationWithTool2, the feature's GenerateOpPlan). None is tried: RunCam then
    ' makes SOLIDWORKS CAM's own operation plan for the whole part (CamPlanFallback, the Generate Operation Plan button).
    If NO_SINGLE_INSERTS Then
        NoteText "no single operation is added (each way crashed SOLIDWORKS CAM in the field); the whole-part operation plan follows"
        Exit Function
    End If
    On Error Resume Next
    If Risky("ICWFeature.GenerateOpPlan") Then
        Called "ICWFeature.GenerateOpPlan": Q(feats(1), "ICWFeature").GenerateOpPlan CW_GOP_REGENERATE
        Soft
        RiskyDone
        Called "ICWFeature.GetOperationList": Set planned = CamItems(Q(feats(1), "ICWFeature").GetOperationList())
        Soft
        If Not planned Is Nothing Then
            For Each p In planned
                nm = NameOf(p)
                If op Is Nothing And WordMatches(nm, opKind) Then
                    Set op = p
                    NoteText "operation " & nm & " from the feature's operation plan (ICWFeature.GenerateOpPlan)"
                Else
                    NoteText "planned " & nm & " deleted"
                    Called "ICWMachine5.DeleteOperationByName": Q(cwMach, "ICWMachine5").DeleteOperationByName nm, False
                    Soft
                End If
            Next p
        End If
        If Not op Is Nothing Then
            AddOtherFeatures op, feats
            FitTool op, tool
            Set InsertOp = op
            Exit Function
        End If
    End If
    types = OpTypes(opKind)
    For t = 0 To UBound(types)
        For r = 1 To 6
            If Risky("insert type " & CStr(types(t)) & " route " & CStr(r)) Then
                Set op = Nothing
                Err.Clear
                Set op = TryInsert(opSetup, feats, CLng(types(t)), r, tool)
                RiskyDone
                If Err.Number <> 0 Then
                    tried = tried & IIf(Len(tried) > 0, ", ", "") & CStr(types(t)) & "/" & CStr(r) & " refused " & Hex$(Err.Number)
                    Err.Clear
                ElseIf op Is Nothing Then
                    tried = tried & IIf(Len(tried) > 0, ", ", "") & CStr(types(t)) & "/" & CStr(r) & " nothing"
                Else
                    Called "ICWOperation.GetName": nm = NameOf(op)
                    If WordMatches(nm, opKind) Then
                        NoteText "operation " & nm & " = type " & CStr(types(t)) & " by route " & CStr(r) & IIf(Len(tried) > 0, " (before: " & tried & ")", "")
                        If r >= 4 Then AddOtherFeatures op, feats
                        FitTool op, tool
                        Set InsertOp = op
                        Exit Function
                    End If
                    NoteText "type " & CStr(types(t)) & " route " & CStr(r) & " gave " & nm & ", deleted"
                    Called "ICWMachine5.DeleteOperationByName": Q(cwMach, "ICWMachine5").DeleteOperationByName nm, False
                    Soft
                End If
            End If
        Next r
    Next t
    If Len(tried) > 0 Then NoteText "type/route tried: " & tried
End Function

Private Function WordMatches(ByVal opName As String, ByVal opKind As String) As Boolean
    ' The operation's name carries the kind's word; a centre or spot drill is not the drilling operation.
    Dim nm As String
    nm = LCase$(opName)
    WordMatches = (InStr(nm, OpWord(opKind)) > 0)
    If opKind = "drill" And (InStr(nm, "center") > 0 Or InStr(nm, "centre") > 0 Or InStr(nm, "spot") > 0) Then WordMatches = False
End Function

Private Sub AddOtherFeatures(ByVal op As Object, ByVal feats As Collection)
    Dim i As Long
    On Error Resume Next
    For i = 2 To feats.Count
        Called "ICWOperation.AddFeature": Q(op, "ICWOperation").AddFeature feats(i)
        Soft
    Next i
End Sub

Private Sub FitTool(ByVal op As Object, ByVal tool As Object)
    ' Sets the recipe's tool on the operation and notes the station the operation reads back.
    Dim got As Object, gotStn As Long, wantStn As Long
    On Error Resume Next
    If tool Is Nothing Then Exit Sub
    Called "ICWMillOperation3.SetTool": Q(op, "ICWMillOperation3").SetTool tool
    Soft
    Called "ICWOperation.IGetTool": Set got = Q(op, "ICWOperation").IGetTool()
    Soft
    If got Is Nothing Then Exit Sub
    Called "ICWTool.StnNo": gotStn = -1: wantStn = -1
    gotStn = CLng(Q(got, "ICWTool").StnNo)
    wantStn = CLng(Q(tool, "ICWTool").StnNo)
    Soft
    If gotStn >= 0 And gotStn <> wantStn Then NoteText "the operation's tool reads station " & CStr(gotStn) & ", not " & CStr(wantStn)
    Err.Clear
End Sub

' C11: spindle speed and feed of one operation, set on the operation (feed-speed method "by operation") and read back.
Private Sub CamFeeds(ByVal op As Object, ByVal f As Variant)
    ' Feeds are lengths per minute, so they go through Cu like every length (mm/min in a mm document).
    Dim nc As Object, rpm As Double, feed As Double, gotRpm As Double, gotFeed As Double, pct As Boolean
    rpm = Val(f(2))
    feed = Val(f(3))
    If Not StepBegin("C11", CStr(f(0)) & ": " & CStr(f(2)) & " rpm, " & CStr(f(3)) & " mm/min") Then Exit Sub
    On Error GoTo Bad
    Called "ICWMillOperation3.IGetNCParam": Set nc = Q(op, "ICWMillOperation3").IGetNCParam()
    If nc Is Nothing Then Err.Raise CHECK_ERR, , "the operation has no NC parameters"
    On Error Resume Next
    Called "ICWNCParam4.SetSpeedFeedMethod": Q(nc, "ICWNCParam4").SetSpeedFeedMethod CW_FEED_SPEED_BY_OPERATION
    Soft
    Called "ICWNCParam4.SetLinkSFStatus": Q(nc, "ICWNCParam4").SetLinkSFStatus False
    Soft
    On Error GoTo Bad
    Called "ICWNCParam4.SetSpndlSpeed": Q(nc, "ICWNCParam4").SetSpndlSpeed rpm
    If CStr(f(0)) = "drill" Then
        ' A drill's feed is its plunge (Z) feed, not a percentage.
        Called "ICWNCParam4.SetZFeedrate": Q(nc, "ICWNCParam4").SetZFeedrate Cu(feed), False
        ' GetZFeedrate is listed twice (with and without arguments), so the unambiguous GetZFeedrate2 reads it back.
        Called "ICWNCParam4.GetZFeedrate2": Q(nc, "ICWNCParam4").GetZFeedrate2 gotFeed, pct
        If pct Then Err.Raise CHECK_ERR, , "the Z feed reads back as a percentage (" & Num(gotFeed, "0.##") & " %)"
    Else
        Called "ICWNCParam4.XYFeed": Q(nc, "ICWNCParam4").XYFeed = Cu(feed)
        gotFeed = Q(nc, "ICWNCParam4").XYFeed
    End If
    Called "ICWNCParam4.GetSpndlSpeed": gotRpm = Q(nc, "ICWNCParam4").GetSpndlSpeed()
    If Abs(gotRpm - rpm) > 0.5 Or Abs(InMm(gotFeed) - feed) > 0.05 Then Err.Raise CHECK_ERR, , "read back " & Num(gotRpm, "0.##") & " rpm, " & Num(InMm(gotFeed), "0.##") & " mm/min"
    StepOk
    Exit Sub
Bad:
    StepSoftFail Err.Number, Err.Description
End Sub

' C15 / C16: the recipe's own parameters of one operation (stepover, stepdown, depth, tabs, chamfer, pattern, drill cycle).
Private Sub CamDetail(ByVal op As Object, ByVal f As Variant, ByVal feats As Collection)
    Dim opKind As String, p As Object, tabs As Object, feat As Variant, depth As Double, stepId As String
    opKind = CStr(f(0))
    stepId = IIf(opKind = "drill", "C16", "C15")
    If Not StepBegin(stepId, opKind & ": " & CStr(f(4))) Then Exit Sub
    On Error GoTo Bad
    Select Case opKind
        Case "face"
            Called "ICWFaceMillOp.SetMaxStepOver": Q(op, "ICWFaceMillOp").SetMaxStepOver Cu(Val(f(5))), False
        Case "pocket", "adaptive2d"
            If opKind = "adaptive2d" Then
                Called "ICWRghMillOp.PocketMethod": Q(op, "ICWRghMillOp").PocketMethod = CW_ADAPTIVE_ROUGHING
                ' Fusion's optimal load is the adaptive cut's radial engagement: the rough mill stepover, in mm.
                Called "ICWRghMillOp.SetStepover": Q(op, "ICWRghMillOp").SetStepover False, Cu(Val(f(5)))
                Called "ICWRghMillOp.SideAllow": Q(op, "ICWRghMillOp").SideAllow = Cu(Val(f(6)))
                Called "ICWRghMillOp.DepthAllow": Q(op, "ICWRghMillOp").DepthAllow = Cu(Val(f(7)))
                Called "ICWRghMillOp.FirstDepthAmt": Q(op, "ICWRghMillOp").FirstDepthAmt = Cu(Val(f(8)))
                Called "ICWRghMillOp.SbsqDepthAmt": Q(op, "ICWRghMillOp").SbsqDepthAmt = Cu(Val(f(8)))
            Else
                Called "ICWRghMillOp.SetStepover": Q(op, "ICWRghMillOp").SetStepover False, Cu(Val(f(5)))
                Called "ICWRghMillOp.FirstDepthAmt": Q(op, "ICWRghMillOp").FirstDepthAmt = Cu(Val(f(6)))
                Called "ICWRghMillOp.SbsqDepthAmt": Q(op, "ICWRghMillOp").SbsqDepthAmt = Cu(Val(f(6)))
            End If
        Case "contour", "chamfer"
            If opKind = "chamfer" Then
                Called "ICWFinishMillOp3.SetIsChamferMachining": Q(op, "ICWFinishMillOp3").SetIsChamferMachining True
                Called "ICWFinishMillOp3.SetChamferLength": Q(op, "ICWFinishMillOp3").SetChamferLength Cu(Val(f(5)))
            Else
                Called "ICWFinishMillOp3.FirstDepthCut": Q(op, "ICWFinishMillOp3").FirstDepthCut = Cu(Val(f(5)))
                Called "ICWFinishMillOp3.MaxDepthCut": Q(op, "ICWFinishMillOp3").MaxDepthCut = Cu(Val(f(5)))
                ' 1 below the bottom of the contour: the machining depth of the perimeter feature plus 1.
                For Each feat In feats
                    Called "ICWMillOperation3.GetMachiningDepthValue": depth = Q(op, "ICWMillOperation3").GetMachiningDepthValue(feat)
                    Called "ICWMillOperation3.SetOverrideMachiningDepth": Q(op, "ICWMillOperation3").SetOverrideMachiningDepth feat, True
                    Called "ICWMillOperation3.SetMachiningDepthValue": Q(op, "ICWMillOperation3").SetMachiningDepthValue feat, depth + Cu(Val(f(6)))
                    NoteText "machining depth " & Num(depth, "0.####") & " -> " & Num(depth + Cu(Val(f(6))), "0.####")
                Next feat
                If Val(f(7)) = 1 Then
                    Called "ICWFinishMillOp3.TabCutting": Q(op, "ICWFinishMillOp3").TabCutting = True
                    Called "ICWFinishMillOp3.TabCuttingApplyToAll": Q(op, "ICWFinishMillOp3").TabCuttingApplyToAll = True
                    Called "ICWFinishMillOp3.IGetTabCuttingData": Set tabs = Q(op, "ICWFinishMillOp3").IGetTabCuttingData(feats(1))
                    If tabs Is Nothing Then Err.Raise CHECK_ERR, , "no tab data for the perimeter"
                    Called "ICWTabCuttingData.TabLength": Q(tabs, "ICWTabCuttingData").TabLength = Cu(5)
                    Called "ICWTabCuttingData.TabThickness": Q(tabs, "ICWTabCuttingData").TabThickness = Cu(2)
                    ' 50 apart on the 200 mm perimeter is 4 tabs: both are set, so the positioning method does not matter.
                    Called "ICWTabCuttingData.DistBetwnTabs": Q(tabs, "ICWTabCuttingData").DistBetwnTabs = Cu(50)
                    On Error Resume Next
                    Called "ICWTabCuttingData.NoOfTabs": Q(tabs, "ICWTabCuttingData").NoOfTabs = 4
                    Soft
                    Called "ICWTabCuttingData.MethodOfTabPos": NoteText "tab positioning method reads " & CStr(Q(tabs, "ICWTabCuttingData").MethodOfTabPos)
                    Soft
                    On Error GoTo Bad
                End If
            End If
        Case "drill"
            If Val(f(6)) > 0 Then
                Called "ICWDrillOp.DrillType": Q(op, "ICWDrillOp").DrillType = CW_DRILL_TYPE_PECKING
                Called "ICWDrillOp.SetPeckingAmt": Q(op, "ICWDrillOp").SetPeckingAmt Cu(Val(f(6))), Cu(Val(f(6)))
            Else
                Called "ICWDrillOp.DrillType": Q(op, "ICWDrillOp").DrillType = CW_DRILL_TYPE_DRILLING
            End If
            ' Break-through 1: the drill tip goes through, and the depth is the hole's depth plus 1.
            For Each feat In feats
                On Error Resume Next
                Called "ICWOperation.AddTipLength": Q(op, "ICWOperation").AddTipLength(feat) = True
                Soft
                On Error GoTo Bad
                Called "ICWMillOperation3.GetMachiningDepthValue": depth = Q(op, "ICWMillOperation3").GetMachiningDepthValue(feat)
                Called "ICWMillOperation3.SetOverrideMachiningDepth": Q(op, "ICWMillOperation3").SetOverrideMachiningDepth feat, True
                Called "ICWMillOperation3.SetMachiningDepthValue": Q(op, "ICWMillOperation3").SetMachiningDepthValue feat, depth + Cu(Val(f(5)))
            Next feat
        Case "adaptive3d"
            Called "ICWAdv3xRghMillOp.IGetPatternParam": Set p = Q(op, "ICWAdv3xRghMillOp").IGetPatternParam()
            Called "ICWRoughPatternParam.PatternType": Q(p, "ICWRoughPatternParam").PatternType = CW_ROUGH_PATTERN_ADAPTIVE
            Called "ICWRoughPatternParam.SetMaxStepOver": Q(p, "ICWRoughPatternParam").SetMaxStepOver Cu(Val(f(5))), False
            Called "ICWAdv3xRghMillOp.IGetAreaClearanceParam": Set p = Q(op, "ICWAdv3xRghMillOp").IGetAreaClearanceParam()
            Called "ICWAdvanceRoughParam.CutAmount": Q(p, "ICWAdvanceRoughParam").CutAmount = Cu(Val(f(6)))
            Called "ICWAdvanceRoughParam.MaxCutAmount": Q(p, "ICWAdvanceRoughParam").MaxCutAmount = Cu(Val(f(6)))
            Called "ICWAdvanceRoughParam.XYAllowance": Q(p, "ICWAdvanceRoughParam").XYAllowance = Cu(Val(f(7)))
            Called "ICWAdvanceRoughParam.ZAllowance": Q(p, "ICWAdvanceRoughParam").ZAllowance = Cu(Val(f(8)))
        Case "parallel"
            Called "ICWAdv3xPatternProjectOp.IGetPatternProjectParam": Set p = Q(op, "ICWAdv3xPatternProjectOp").IGetPatternProjectParam()
            Called "ICWAdvancePatternProjectParam.PatternType": Q(p, "ICWAdvancePatternProjectParam").PatternType = PATTERNPROJECTTYPE_SLICE
            Called "ICWAdvancePatternProjectParam.CutAngle": Q(p, "ICWAdvancePatternProjectParam").CutAngle = Val(f(6))
            Called "ICWAdvancePatternProjectParam.XYStepoverMethod": Q(p, "ICWAdvancePatternProjectParam").XYStepoverMethod = PATTERNXYSTEPOVERMETHOD_DISTANCE
            Called "ICWAdvancePatternProjectParam.CutAmount": Q(p, "ICWAdvancePatternProjectParam").CutAmount = Cu(Val(f(5)))
        Case "scallop"
            Called "ICWAdv3xStepoverOp.IGetStepOverAdvanceParam": Set p = Q(op, "ICWAdv3xStepoverOp").IGetStepOverAdvanceParam()
            Called "ICWAdvanceStepOverParam.Method": Q(p, "ICWAdvanceStepOverParam").Method = PASSMETHOD_3DSTEPOVER
            On Error Resume Next
            Called "ICWAdvanceStepOverParam.VISIStepoverMethod": Q(p, "ICWAdvanceStepOverParam").VISIStepoverMethod = CW_VISISTEPOVERMETHOD_CONSTANT
            Soft
            Called "ICWAdvanceStepOverParam.ConstantCutAmt": Q(p, "ICWAdvanceStepOverParam").ConstantCutAmt = Cu(Val(f(5)))
            Soft
            On Error GoTo Bad
            Called "ICWAdvanceStepOverParam.CutAmount": Q(p, "ICWAdvanceStepOverParam").CutAmount = Cu(Val(f(5)))
    End Select
    StepOk
    Exit Sub
Bad:
    StepSoftFail Err.Number, Err.Description
End Sub

' C12: generate the toolpaths and check every operation has one.
Private Sub LoadCrashSkips()
    Dim fs As Object, ts As Object, s As String, path As String, list As String
    Set crashSkips = CreateObject("Scripting.Dictionary")
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    path = crashRoot & "\cam-crash-marker.txt"
    list = crashRoot & "\cam-crash-skips.txt"
    If fs.FileExists(path) Then
        Set ts = fs.OpenTextFile(path, 1)
        s = Trim$(ts.ReadLine)
        ts.Close
        If Len(s) > 0 Then
            Set ts = fs.OpenTextFile(list, 8, True)
            ts.WriteLine s
            ts.Close
            AppendLog "setup", "crash guard", "the last run crashed SolidWorks at " & s & "; it is skipped from now on"
        End If
        fs.DeleteFile path, True
    End If
    If fs.FileExists(list) Then
        Set ts = fs.OpenTextFile(list, 1)
        Do While Not ts.AtEndOfStream
            s = Trim$(ts.ReadLine)
            If Len(s) > 0 Then
                If Not crashSkips.Exists(KeyOf(s)) Then crashSkips.Add KeyOf(s), s
            End If
        Loop
        ts.Close
    End If
    ' Known from the field runs of 2026-12-01: these crashed SolidWorks CAM 2026 SP2 (rounds 12, 14: InsertOperation with the
    ' features as a Variant array; rounds 16, 17: the feature's GenerateOpPlan). Skipped from the start.
    Dim known As Variant, kk As Variant
    known = Array("ICWFeature.GenerateOpPlan", "insert type 0 route 2", "insert type 1 route 2", "insert type 2 route 2", "insert type 8 route 2", _
        "insert type 9 route 2", "insert type 12 route 2", "insert type 14 route 2", "insert type 15 route 2", "insert type 16 route 2", "insert type 17 route 2", "insert type 20 route 2")
    For Each kk In known
        If Not crashSkips.Exists(CStr(kk)) Then crashSkips.Add CStr(kk), "field run|" & CStr(kk)
    Next kk
    If crashSkips.Count > 0 Then AppendLog "setup", "crash guard", CStr(crashSkips.Count) & " call(s) skipped because they crashed SolidWorks before: " & Join(crashSkips.Items, "; ")
    Err.Clear
End Sub

Private Function KeyOf(ByVal markerLine As String) As String
    ' "recipe|what" -> "what": a call that crashed once is skipped for every recipe.
    Dim p As Long
    p = InStr(markerLine, "|")
    KeyOf = Mid$(markerLine, p + 1)
End Function

Private Function Risky(ByVal what As String) As Boolean
    ' True (and the marker written) when the call may go ahead; False when it crashed SolidWorks in an earlier run.
    Dim fs As Object, ts As Object
    If crashSkips Is Nothing Then Set crashSkips = CreateObject("Scripting.Dictionary")
    If crashSkips.Exists(what) Then
        NoteText what & " skipped: it crashed SolidWorks in an earlier run"
        Exit Function
    End If
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set ts = fs.CreateTextFile(crashRoot & "\cam-crash-marker.txt", True)
    ts.WriteLine currentId & "|" & what
    ts.Close
    Err.Clear
    Risky = True
End Function

Private Sub RiskyDone()
    Dim fs As Object
    On Error Resume Next
    Set fs = CreateObject("Scripting.FileSystemObject")
    Dim path As String
    path = crashRoot & "\cam-crash-marker.txt"
    If fs.FileExists(path) Then fs.DeleteFile path, True
    Err.Clear
End Sub

Private Sub CamPlanFallback()
    Dim osList As Collection, ops As Collection, os As Variant, p As Variant
    If Not StepBegin("C10", "fallback: SOLIDWORKS CAM's own operation plan for the whole part") Then Exit Sub
    On Error Resume Next
    If Risky("ICWApp5.ActiveDocGOP") Then
        Called "ICWApp5.ActiveDocGOP": Q(cwApp, "ICWApp5").ActiveDocGOP CW_GOP_REGENERATE
        Soft
        RiskyDone
    End If
    Called "ICWMachine5.IGetEnumOpSetups": Set osList = CamItems(Q(cwMach, "ICWMachine5").IGetEnumOpSetups())
    Soft
    If Not osList Is Nothing Then
        For Each os In osList
            Set ops = Nothing
            Called "ICWBaseOpSetup.IGetEnumOperations": Set ops = CamItems(Q(os, "ICWBaseOpSetup").IGetEnumOperations())
            Soft
            If Not ops Is Nothing Then
                For Each p In ops
                    opObjs.Add p
                Next p
            End If
        Next os
    End If
    Err.Clear
    rowNotes = rowNotes & IIf(Len(rowNotes) > 0, "; ", "") & "operations from SOLIDWORKS CAM's own operation plan (TechDB), not the recipe's"
    If opObjs.Count = 0 Then
        StepSoftFail CHECK_ERR, "the whole-part operation plan made no operations"
        Exit Sub
    End If
    On Error GoTo Bad
    NoteText CStr(opObjs.Count) & " operation(s) from the operation plan"
    planUsed = True
    StepOk
    Exit Sub
Bad:
    StepSoftFail Err.Number, Err.Description
End Sub

Private Sub CamToolpaths()
    Dim op As Variant, missing As String, done As Boolean, waited As Double, started As Double, route As String, n As Long, limit As Double
    If Not StepBegin("C12", "generate toolpaths") Then Exit Sub
    On Error Resume Next
    If Not Risky("ICWPartDoc2.GenerateToolpath") Then
        StepSoftFail CHECK_ERR, "generate toolpaths skipped: it crashed SolidWorks in an earlier run"
        Exit Sub
    End If
    Called "ICWPartDoc2.GenerateToolpath": Q(cwDoc, "ICWPartDoc2").GenerateToolpath
    RiskyDone
    route = "ICWPartDoc2.GenerateToolpath"
    If Err.Number <> 0 Then
        Soft
        Called "ICWApp5.ActiveDocGTP": Q(cwApp, "ICWApp5").ActiveDocGTP
        route = "ICWApp5.ActiveDocGTP"
    End If
    If Err.Number <> 0 Then
        Soft
        route = "ICWOpSetup3.GenerateToolpath"
        For n = 1 To 2
            If Not cwOpSetup(n) Is Nothing Then
                Called "ICWOpSetup3.GenerateToolpath": Q(cwOpSetup(n), "ICWOpSetup3").GenerateToolpath
                Soft
            End If
        Next n
    End If
    Err.Clear
    ' Toolpaths may finish in the background: wait for ICWApp5.IsBackgroundProcessForGTPOver, at most what is left of the
    ' recipe's 2 minutes (at least 15 s), so one slow toolpath cannot hold the whole run.
    limit = RECIPE_BUDGET_S - RecipeSeconds()
    If limit < 15 Then limit = 15
    started = Timer
    Do
        done = True
        Called "ICWApp5.IsBackgroundProcessForGTPOver": done = Q(cwApp, "ICWApp5").IsBackgroundProcessForGTPOver
        Err.Clear
        If done Then Exit Do
        DoEvents
        waited = Timer - started
        If waited < 0 Then waited = waited + 86400#
    Loop While waited < limit
    If Not done Then NoteText "toolpaths still generating after " & Format$(waited, "0") & " s"
    For Each op In opObjs
        done = False
        Called "ICWOperation.GetIsToolpathGenerated": done = Q(op, "ICWOperation").GetIsToolpathGenerated()
        If Err.Number <> 0 Then
            Soft
            done = False
        End If
        If Not done Then missing = missing & IIf(Len(missing) > 0, ", ", "") & NameOf(op)
    Next op
    On Error GoTo Bad
    If Len(missing) > 0 Then Err.Raise CHECK_ERR, , "no toolpath for " & missing & " after " & route
    NoteText "by " & route
    toolpathsOk = True
    StepOk
    Exit Sub
Bad:
    StepFail Err.Number, Err.Description
End Sub

' C14 (optional): post the program to <id>__fanuc.nc / <id>__haas.nc in the output folder.
Private Sub CamPostFile(ByVal id As String)
    Dim path As String, fs As Object, allowed As Boolean, item As Object
    path = runFolder & "\" & OutName(id) & "__" & LCase$(PostName(id)) & ".nc"
    If Not StepBegin("C14", "post process to " & OutName(id) & "__" & LCase$(PostName(id)) & ".nc (optional)") Then Exit Sub
    Set fs = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    allowed = True
    Called "ICWDoc3.IsPostingAllowed": allowed = Q(cwDoc, "ICWDoc3").IsPostingAllowed()
    Soft
    If Not allowed Then
        StepOptionalFail "this SOLIDWORKS CAM licence does not allow posting"
        Exit Sub
    End If
    Called "ICWPartDoc2.PostProcess": Q(cwDoc, "ICWPartDoc2").PostProcess path
    Soft
    If Not fs.FileExists(path) Then
        Called "ICWOpSetup3.PostProcess": Q(cwOpSetup(1), "ICWOpSetup3").PostProcess path
        Soft
    End If
    Err.Clear
    If Not fs.FileExists(path) Then
        ' The post may add its own extension: any SW-<id>__<post>.* it wrote is renamed to the .nc name.
        For Each item In fs.GetFolder(runFolder).Files
            If LCase$(fs.GetBaseName(item.Name)) = LCase$(fs.GetBaseName(path)) And Not fs.FileExists(path) Then
                fs.MoveFile item.Path, path
                NoteText "posted as " & item.Name & ", renamed to .nc"
            End If
        Next item
        Err.Clear
    End If
    If fs.FileExists(path) Then
        StepOk
    Else
        StepOptionalFail "no program was written (" & curNote & ")"
    End If
End Sub

' C13 and R1..R3: read the answer-key values back from CAM into the results.json row (tool table, stock, setups, operations, post).
' The listing has no member that writes the tool library to a file (ICWToolcrib4.SaveActiveToolCribAs writes into the volunteer's
' TechDB, which the macro must not change), so the tool table is read back here instead of exported.

Private Sub CamPairChanges(ByVal id As String)
    Dim v As Variant, op As Variant, tool As Object, nc As Object, action As Variant
    Dim outcome As String, why As String, e As Long, posts As Variant, candidate As Variant, chosenPost As String
    v = PairValues(id)
    For Each action In Array("origin", "axis", "diameter", "flutes", "station", "feed", "post")
        outcome = "not_done": why = "crash skip"
        If Risky("controlled pair " & CStr(action)) Then
            On Error Resume Next
            Err.Clear
            Select Case CStr(action)
                Case "origin"
                    ' Explicit coordinates are experimental; type 0 is not field verified.
                    Q(cwOpSetup(1), "ICWOpSetup3").SetMillSetUpOrigin 0, "", Cu(Val(v(1))), Cu(Val(v(2))), Cu(Val(v(3)))
                Case "axis"
                    Q(cwSetup(1), "ICWBaseSetup").Axis = Vec3(Val(v(4)), Val(v(5)), Val(v(6)))
                Case "post"
                    If id = "P05-post" Then
                        posts = Q(cwMach, "ICWMachine5").GetPostProcessorList(False)
                        chosenPost = ""
                        If IsArray(posts) Then
                            For Each candidate In posts
                                If InStr(LCase$(CStr(candidate)), "m3axis-tutorial") = 0 And Len(chosenPost) = 0 Then chosenPost = CStr(candidate)
                            Next candidate
                        End If
                        If Len(chosenPost) = 0 Then
                            Err.Raise CHECK_ERR, , "second installed post unavailable; tutorial post retained"
                        Else
                            Q(cwMach, "ICWMachine5").SetController chosenPost, ""
                        End If
                    End If
                Case Else
                    If opObjs.Count = 0 Then Err.Raise CHECK_ERR, , "whole-part plan has no operation"
                    If Err.Number = 0 Then
                        Set op = opObjs.Item(1)
                        Set tool = Q(op, "ICWOperation").IGetTool()
                        Select Case CStr(action)
                            Case "diameter": Q(tool, "ICWTool").CutDiameter = Cu(Val(v(7)))
                            Case "flutes": Q(tool, "ICWMillTool").NoOfFlutes = Val(v(8))
                            Case "station": Q(tool, "ICWTool").StnNo = Val(v(9))
                            Case "feed"
                                Set nc = Q(op, "ICWMillOperation3").IGetNCParam()
                                Q(nc, "ICWNCParam4").XYFeed = Cu(Val(v(11)))
                        End Select
                    End If
            End Select
            e = Err.Number: why = Err.Description
            RiskyDone
            On Error GoTo 0
            If e = 0 Then outcome = "applied_unverified"
        End If
        If Len(stepJson) > 0 Then stepJson = stepJson & ","
        stepJson = stepJson & "{""step"":" & Quote("pair " & CStr(action)) & ",""optional"":true,""status"":" & Quote(outcome) & ",""reason"":" & Quote(why) & "}"
    Next action
End Sub

Private Sub CamReadback(ByVal id As String)
    Dim s As String, wp As Object, x0 As Double, y0 As Double, z0 As Double, x1 As Double, y1 As Double, z1 As Double, ok As Boolean
    Dim n As Long, ox As Double, oy As Double, oz As Double, t As Variant, k As Long, op As Variant, nc As Object, tool As Object, part As String
    Dim tl As Collection, zf As Double, pct As Boolean, item As String, comment As String
    If Len(failedStep) > 0 Then
        readbackJson = "{""state"":" & Quote("not read: CAM step " & failedStep & " failed") & "}"
        Exit Sub
    End If
    If Not StepBegin("C13", "read back the tool table, stock, setups and operations") Then Exit Sub
    On Error Resume Next
    s = "{""state"":""read"""
    Called "ICWMachine5.IGetWorkpiece": Set wp = Q(cwMach, "ICWMachine5").IGetWorkpiece()
    Called "ICWMillWorkpiece.GetBoundingBoxSize": ok = Q(wp, "ICWMillWorkpiece").GetBoundingBoxSize(x0, y0, z0, x1, y1, z1)
    If Err.Number = 0 And ok Then
        s = s & ",""stock_box"":[" & Num(x0, "0.####") & "," & Num(y0, "0.####") & "," & Num(z0, "0.####") & "," & Num(x1, "0.####") & "," & Num(y1, "0.####") & "," & Num(z1, "0.####") & "]"
    Else
        s = s & ",""stock_box"":" & Quote("error: " & Err.Description)
    End If
    Err.Clear
    s = s & ",""setups"":["
    For n = 1 To Setups(id)
        If n > 1 Then s = s & ","
        part = ""
        Called "ICWBaseOpSetup.GetSetupName": part = Q(cwOpSetup(n), "ICWBaseOpSetup").GetSetupName()
        Err.Clear
        ox = 0: oy = 0: oz = 0
        Called "ICWBaseOpSetup.GetSetupOriginInFCSSpace": Q(cwOpSetup(n), "ICWBaseOpSetup").GetSetupOriginInFCSSpace ox, oy, oz
        s = s & "{""name"":" & Quote(part) & ",""origin"":" & IIf(Err.Number = 0, "[" & Num(ox, "0.####") & "," & Num(oy, "0.####") & "," & Num(oz, "0.####") & "]", Quote("error: " & Err.Description))
        Err.Clear
        Called "ICWBaseSetup.Axis": s = s & ",""part_setup_axis"":" & Quote(AxisText(Q(cwSetup(n), "ICWBaseSetup").Axis))
        Err.Clear
        Called "ICWBaseSetup.IsReverseDirection": s = s & ",""part_setup_reversed"":" & IIf(Q(cwSetup(n), "ICWBaseSetup").IsReverseDirection(), "true", "false")
        Err.Clear
        s = s & "}"
    Next n
    s = s & "],""operations"":["
    k = 0
    For Each op In opObjs
        k = k + 1
        If k > 1 Then s = s & ","
        s = s & "{""setup"":" & Split(opSpecs(k), ";")(0) & ",""name"":" & Quote(NameOf(op))
        Set tool = Nothing
        Called "ICWOperation.IGetTool": Set tool = Q(op, "ICWOperation").IGetTool()
        If Not tool Is Nothing Then
            Called "ICWTool.StnNo": s = s & ",""tool_station"":" & Num(CDbl(Q(tool, "ICWTool").StnNo), "0")
            Called "ICWTool.CutDiameter": s = s & ",""tool_dia"":" & Num(CDbl(Q(tool, "ICWTool").CutDiameter), "0.####")
            Called "ICWTool.ToolType": s = s & ",""tool_type"":" & CStr(Q(tool, "ICWTool").ToolType)
        End If
        Err.Clear
        Set nc = Nothing
        Called "ICWMillOperation3.IGetNCParam": Set nc = Q(op, "ICWMillOperation3").IGetNCParam()
        If Not nc Is Nothing Then
            Called "ICWNCParam4.GetSpndlSpeed": s = s & ",""rpm"":" & Num(Q(nc, "ICWNCParam4").GetSpndlSpeed(), "0.##")
            Called "ICWNCParam4.XYFeed": s = s & ",""xy_feed"":" & Num(Q(nc, "ICWNCParam4").XYFeed, "0.##")
            Called "ICWNCParam4.GetZFeedrate2": Q(nc, "ICWNCParam4").GetZFeedrate2 zf, pct
            If Err.Number = 0 Then s = s & ",""z_feed"":" & Num(zf, "0.##")
        End If
        Err.Clear
        Called "ICWOperation.GetIsToolpathGenerated": s = s & ",""toolpath"":" & IIf(Q(op, "ICWOperation").GetIsToolpathGenerated(), "true", "false")
        Err.Clear
        s = s & "}"
    Next op
    s = s & "],""tools"":["
    k = 0
    If Not cwCrib Is Nothing Then
        Called "ICWToolcrib4.GetAllTools": Set tl = CamItems(Q(cwCrib, "ICWToolcrib4").GetAllTools())
    End If
    Err.Clear
    If Not tl Is Nothing Then
        For Each t In tl
            ' Each field is read on its own (through ICWTool), so a refused one leaves the entry valid JSON.
            item = "{""station"":" & ToolNum(t, "StnNo", "0") & ",""type"":" & ToolNum(t, "ToolType", "0") & ",""dia"":" & ToolNum(t, "CutDiameter", "0.####")
            comment = "": comment = CStr(Q(t, "ICWTool").Comment)
            Err.Clear
            item = item & ",""comment"":" & Quote(comment) & "}"
            k = k + 1
            If k > 1 Then s = s & ","
            s = s & item
        Next t
    End If
    Err.Clear
    s = s & "]"
    Called "ICWMachine5.GetController": s = s & ",""post"":" & Quote(CStr(Q(cwMach, "ICWMachine5").GetController()))
    Err.Clear
    ' Lengths above are in CAM's unit; cam_units_per_mm says which (1 = mm).
    s = s & ",""cam_units_per_mm"":" & Num(camScale, "0.########")
    readbackJson = s & "}"
    StepOk
End Sub

Private Function ToolNum(ByVal t As Object, ByVal prop As String, ByVal fmt As String) As String
    ' One ICWTool number as JSON, or null when CAM refuses it.
    Dim v As Double
    On Error GoTo Refused
    Select Case prop
        Case "StnNo": Called "ICWTool.StnNo": v = Q(t, "ICWTool").StnNo
        Case "ToolType": Called "ICWTool.ToolType": v = Q(t, "ICWTool").ToolType
        Case Else: Called "ICWTool.CutDiameter": v = Q(t, "ICWTool").CutDiameter
    End Select
    ToolNum = Num(v, fmt)
    Exit Function
Refused:
    ToolNum = "null"
    Err.Clear
End Function

' ---------------------------------------------------------------- preflight (self-test, once per run)
' Right after the add-in connection and the part template, before recipe 1: one throw-away plate (M01a's part, never saved)
' is given a CAM machine, stock, features, a mill setup and one operation of each 2.5-axis kind, so every CAM object the
' recipes use is reached once. For each object: QueryInterface to each interface the recipes call it through, then for
' each member the recipes call, IDispatch::GetIDsOfNames on that interface (read-only: nothing is called), checked against
' the DISPID in the type-library listing. One "preflight" line per interface and per member: ok / missing / error + HRESULT.
' Enum and count read-backs follow. The document is closed without saving; nothing here can stop the run.
Private Sub PreflightCam()
    Dim t0 As Double, why As String, n As Long, list As Variant, s As String, i As Long, ok As Boolean
    Dim wp As Object, setupList As Collection, su As Object, feats As Collection, f As Variant, pocket As Object, perim As Object, hole As Object
    Dim os As Object, op As Object, nc As Object, tool As Object, k As Variant, x0 As Double, y0 As Double, z0 As Double, x1 As Double, y1 As Double, z1 As Double
    Dim tabs As Object, faceF As Object, v As String, events As Object
    On Error GoTo Broke
    t0 = Timer
    currentId = "preflight"
    camScale = 1
    qMisses = ""
    AppendLog "preflight", "begin", "self-test on a throw-away plate (not saved): QueryInterface per interface, GetIDsOfNames per member (nothing is called), then read-backs"
    stepLabel = "preflight: BuildPart"
    Set doc = Nothing
    ' A geometry problem must not cut the self-test short (field run 2026-12-01: the pocket failed and no CAM check ran):
    ' the base block alone is enough for every CAM check.
    On Error Resume Next
    BuildPart "M01a"
    If Err.Number <> 0 Then
        PfLine "BuildPart M01a", "error", ErrText(Err.Number, Err.Description) & "; the CAM checks go on with what was built"
        Err.Clear
    End If
    On Error GoTo Broke
    If doc Is Nothing Then
        PfLine "BuildPart M01a", "error", "no part could be made for the self-test"
        GoTo Finish
    End If
    stepLabel = "preflight: ISldWorks.ActivateDoc3"
    why = EnsureActive()
    If Len(why) > 0 Then PfLine "ISldWorks.ActiveDoc", "error", why
    PfObject "the CAM application", cwApp, "ICWApp5"
    On Error Resume Next
    Set events = Q(cwApp, "ICWApp5").IGetEventNotifier()
    PfObject "the event generator", events, "ICWEventGenerator"
    Err.Clear
    On Error GoTo Broke
    stepLabel = "preflight: ICWApp5.IGetActiveDoc"
    Set cwDoc = Q(cwApp, "ICWApp5").IGetActiveDoc()
    If cwDoc Is Nothing Then
        On Error Resume Next
        Q(cwApp, "ICWApp5").RebuildActiveDocForCAMData
        Set cwDoc = Q(cwApp, "ICWApp5").IGetActiveDoc()
        PfLine "ICWApp5.IGetActiveDoc", IIf(cwDoc Is Nothing, "error", "ok"), "after ICWApp5.RebuildActiveDocForCAMData" & PfErr()
        On Error GoTo Broke
    End If
    PfObject "the CAM part document", cwDoc, "ICWDoc3,ICWPartDoc2,ICWObject"
    If cwDoc Is Nothing Then GoTo Finish
    On Error Resume Next
    v = "": v = CStr(Q(cwDoc, "ICWDoc3").GetDocType())
    PfRead "ICWDoc3.GetDocType", v, "1 = CW_DOCUMENT_PART"
    v = "": v = CStr(Q(cwDoc, "ICWDoc3").IGetDocUnits())
    PfRead "ICWDoc3.IGetDocUnits", v, "before SetDocUnits; 0 = CW_MM, 3 = CW_INCHES"
    Q(cwDoc, "ICWDoc3").SetDocUnits CW_MM
    PfLine "ICWDoc3.SetDocUnits", IIf(Err.Number = 0, "ok", "error"), "CW_MM" & PfErr()
    v = "": v = CStr(Q(cwDoc, "ICWDoc3").IGetDocUnits())
    PfRead "ICWDoc3.IGetDocUnits", v, "after SetDocUnits CW_MM (0)"
    v = "": v = CStr(Q(cwApp, "ICWApp5").GetUseDocumentUnit())
    PfRead "ICWApp5.GetUseDocumentUnit", v, "True = API lengths in the document's units"
    v = "": v = CStr(Q(cwApp, "ICWApp5").GetVersion())
    PfRead "ICWApp5.GetVersion", v, ""
    v = "": v = CStr(Q(cwApp, "ICWApp5").GetNumMachineOfType(CW_MACHINE_TYPE_MILL))
    PfRead "ICWApp5.GetNumMachineOfType", v, "mills in the machine library"
    v = "": v = CStr(CamItems(Q(cwApp, "ICWApp5").GetMachines(CW_MACHINE_TYPE_MILL)).Count)
    PfRead "ICWApp5.GetMachines", v, "items"
    v = "": v = CStr(Q(cwApp, "ICWApp5").GetToolcribCount(CW_MACHINE_TYPE_MILL))
    PfRead "ICWApp5.GetToolcribCount", v, "mill tool cribs"
    v = "": v = IIf(Len(Q(cwApp, "ICWApp5").IGetTechDBPath()) > 0, "set", "empty")
    PfRead "ICWApp5.IGetTechDBPath", v, "the TechDB path (not written here)"
    v = "": v = CStr(Q(cwDoc, "ICWDoc3").IsPostingAllowed())
    PfRead "ICWDoc3.IsPostingAllowed", v, ""
    For Each k In Array(CW_EMF_FEAT_TYPE_HOLES, CW_EMF_FEAT_TYPE_NON_HOLES, CW_EMF_FEAT_TYPE_PART_PERIMETER, CW_EMF_FEAT_TYPE_FACE)
        v = "": v = CStr(Q(cwDoc, "ICWDoc3").GetEMFFeatTypeOptions(CLng(k)))
        PfRead "ICWDoc3.GetEMFFeatTypeOptions(" & CStr(k) & ")", v, "CWEMFFeatType " & CStr(k)
    Next k
    ' Machine.
    Q(cwDoc, "ICWDoc3").SetMachine CW_MACHINE_TYPE_MILL
    PfLine "ICWDoc3.SetMachine", IIf(Err.Number = 0, "ok", "error"), "CW_MACHINE_TYPE_MILL" & PfErr()
    Set cwMach = Q(cwDoc, "ICWPartDoc2").IGetMachine()
    PfLine "ICWPartDoc2.IGetMachine", IIf(cwMach Is Nothing, "error", "ok"), PfErr()
    PfObject "the machine", cwMach, "ICWMachine5,ICWMillMachine"
    If Not cwMach Is Nothing Then
        v = "": v = CStr(Q(cwMach, "ICWMachine5").MachType)
        PfRead "ICWMachine5.MachType", v, "1 = CW_MACHINE_TYPE_MILL"
        v = "": v = Q(cwMach, "ICWMillMachine").Name
        PfRead "ICWMillMachine.Name", v, ""
        v = "": v = Q(cwMach, "ICWMachine5").GetController()
        PfRead "ICWMachine5.GetController", v, "the post processor"
        list = Empty
        list = Q(cwMach, "ICWMachine5").GetPostProcessorList(False)
        s = ""
        n = 0
        If IsArray(list) Then
            For i = LBound(list) To UBound(list)
                n = n + 1
                If n <= 12 Then s = s & IIf(Len(s) > 0, ", ", "") & CStr(list(i))
            Next i
        End If
        v = "": v = CStr(n)
        PfRead "ICWMachine5.GetPostProcessorList", v, "posts: " & IIf(Len(s) > 0, s, "none") & IIf(n > 12, ", ...", "")
        Set cwCrib = Q(cwMach, "ICWMachine5").IGetToolcrib()
        PfObject "the tool crib", cwCrib, "ICWToolcrib4"
        If Not cwCrib Is Nothing Then
            v = "": v = CStr(CamItems(Q(cwCrib, "ICWToolcrib4").GetAllTools()).Count)
            PfRead "ICWToolcrib4.GetAllTools", v, "tools in the crib"
            v = "": v = CStr(Q(cwCrib, "ICWToolcrib4").NumStations)
            PfRead "ICWToolcrib4.NumStations", v, ""
            v = "": v = Q(cwCrib, "ICWToolcrib4").GetToolCribName()
            PfRead "ICWToolcrib4.GetToolCribName", v, ""
            Set tool = Q(cwCrib, "ICWToolcrib4").AddNewTool(CW_TOOL_MILL)
            PfLine "ICWToolcrib4.AddNewTool", IIf(tool Is Nothing, "error", "ok"), "CW_TOOL_MILL" & PfErr()
            PfObject "a new mill tool", tool, "ICWTool,ICWMillTool"
            Set tool = Q(cwCrib, "ICWToolcrib4").AddNewTool3(CW_DB_TOOL_TYPE_FLAT_MILL)
            PfLine "ICWToolcrib4.AddNewTool3", IIf(tool Is Nothing, "error", "ok"), "CW_DB_TOOL_TYPE_FLAT_MILL" & PfErr()
            Set tool = Q(cwCrib, "ICWToolcrib4").AddNewTool(CW_TOOL_DRILL)
            PfObject "a new drill", tool, "ICWDrillTool"
            Set tool = Q(cwCrib, "ICWToolcrib4").AddNewTool(CW_TOOL_COUNTERSINK)
            PfObject "a new countersink tool", tool, "ICWCounterSinkTool2"
            If Not tool Is Nothing Then
                v = "": v = CStr(Q(tool, "ICWTool").ToolType)
                PfRead "ICWTool.ToolType", v, "9 = CW_TOOL_COUNTERSINK"
            End If
        End If
        Err.Clear
        ' Stock, and the CAM length unit it shows.
        ok = Q(cwDoc, "ICWDoc3").CreateBoundingBoxWorkPiece2(2#, 2#, 1#, 2#, 2#, 0#, False, False, False, "", False)
        PfLine "ICWDoc3.CreateBoundingBoxWorkPiece2", IIf(ok And Err.Number = 0, "ok", "error"), "offsets 2, 2, 1, 2, 2, 0, material default" & PfErr()
        Set wp = Q(cwMach, "ICWMachine5").IGetWorkpiece()
        PfObject "the stock", wp, "ICWMillWorkpiece"
        ok = Q(wp, "ICWMillWorkpiece").GetBoundingBoxSize(x0, y0, z0, x1, y1, z1)
        If ok Then camScale = ScaleFrom(((x1 - x0) - 4) / 60#)
        PfRead "ICWMillWorkpiece.GetBoundingBoxSize", Num(x0, "0.####") & ".." & Num(x1, "0.####") & ", " & Num(y0, "0.####") & ".." & Num(y1, "0.####") & ", " & Num(z0, "0.####") & ".." & Num(z1, "0.####"), _
            "CAM length unit: " & IIf(camScale > 0, UnitName(camScale), "unknown")
        If camScale = 0 Then camScale = 1
        Err.Clear
        ' Features (Extract Machinable Features) and the part setup.
        For Each k In Array(CW_EMF_FEAT_TYPE_HOLES, CW_EMF_FEAT_TYPE_NON_HOLES, CW_EMF_FEAT_TYPE_PART_PERIMETER, CW_EMF_FEAT_TYPE_FACE)
            Q(cwDoc, "ICWDoc3").SetEMFFeatTypeOptions CLng(k), True
        Next k
        PfLine "ICWDoc3.SetEMFFeatTypeOptions", IIf(Err.Number = 0, "ok", "error"), PfErr()
        v = "": v = CStr(Q(cwDoc, "ICWDoc3").ExtractMachinableFeatures())
        PfRead "ICWDoc3.ExtractMachinableFeatures", v, "return value"
        Set setupList = CamItems(Q(cwMach, "ICWMachine5").IGetEnumSetups())
        v = "": v = CStr(setupList.Count)
        PfRead "ICWMachine5.IGetEnumSetups", v, "part setupList after Extract Machinable Features"
        If setupList.Count > 0 Then Set su = setupList(1)
        If su Is Nothing Then
            Set su = Q(cwMach, "ICWMillMachine").InsertMillSetup2(Vec3(0#, 0#, 1#), False, True, Nothing)
            PfLine "ICWMillMachine.InsertMillSetup2", IIf(su Is Nothing, "error", "ok"), "direction (0,0,1)" & PfErr()
        End If
        PfObject "a part setup", su, "ICWBaseSetup,ICWSetup"
        If Not su Is Nothing Then
            v = "": v = AxisText(Q(su, "ICWBaseSetup").Axis)
            PfRead "ICWBaseSetup.Axis", v, ""
            Set feats = SetupFeatures(su)
            s = ""
            For Each f In feats
                s = s & IIf(Len(s) > 0, ", ", "") & NameOf(f) & " (" & FeatKind(f) & ")"
                If FeatKind(f) = "pocket" And pocket Is Nothing Then Set pocket = f
                If FeatKind(f) = "hole" And hole Is Nothing Then Set hole = f
                If FeatKind(f) = "perimeter" And perim Is Nothing Then Set perim = f
                If FeatKind(f) = "face" And faceF Is Nothing Then Set faceF = f
            Next f
            v = "": v = CStr(feats.Count)
            PfRead "ICWBaseSetup.IGetEnumFeatures", v, IIf(Len(s) > 0, s, "none")
            If feats.Count > 0 Then PfObject "a feature", feats(1), "ICWFeature,ICWMillFeature,ICWObject"
            If perim Is Nothing Then
                Set perim = Q(su, "ICWSetup").InsertPerimeterFeature(CW_PERIMETER_FEATURE_BOSS_TYPE)
                PfLine "ICWSetup.InsertPerimeterFeature", IIf(perim Is Nothing, "error", "ok"), PfErr()
            End If
            Err.Clear
            ' The mill setup and one operation per 2.5-axis kind (the operation type enum is the open question).
            Set os = Q(cwMach, "ICWMillMachine").InsertMillOpSetup(su)
            PfLine "ICWMillMachine.InsertMillOpSetup", IIf(os Is Nothing, "error", "ok"), PfErr()
            PfObject "a mill setup", os, "ICWBaseOpSetup,ICWOpSetup3"
            If Not os Is Nothing Then
                Q(os, "ICWOpSetup3").SetMillSetUpOrigin CW_OPSETUP_ORIGIN_TOP_CENTRE, "", 0#, 0#, 0#
                PfLine "ICWOpSetup3.SetMillSetUpOrigin", IIf(Err.Number = 0, "ok", "error"), "CW_OPSETUP_ORIGIN_TOP_CENTRE" & PfErr()
                x0 = 0: y0 = 0: z0 = 0
                Q(os, "ICWBaseOpSetup").GetSetupOriginInFCSSpace x0, y0, z0
                v = "": v = Num(x0, "0.####") & "," & Num(y0, "0.####") & "," & Num(z0, "0.####")
                PfRead "ICWBaseOpSetup.GetSetupOriginInFCSSpace", v, "top centre; the key is 0,0,16 mm"
                x0 = 0: y0 = 0: z0 = 0
                Q(os, "ICWOpSetup3").GetReferencePosition x0, y0, z0
                v = "": v = Num(x0, "0.####") & "," & Num(y0, "0.####") & "," & Num(z0, "0.####")
                PfRead "ICWOpSetup3.GetReferencePosition", v, ""
                Q(os, "ICWOpSetup3").SetWorkpieceCornerAsOrigin CW_WP_VERTEX_TOP_BOTTOMLEFT
                x0 = 0: y0 = 0: z0 = 0
                Q(os, "ICWBaseOpSetup").GetSetupOriginInFCSSpace x0, y0, z0
                v = "": v = Num(x0, "0.####") & "," & Num(y0, "0.####") & "," & Num(z0, "0.####")
                PfRead "ICWOpSetup3.SetWorkpieceCornerAsOrigin", v, "CW_WP_VERTEX_TOP_BOTTOMLEFT read back; front-left is -32,-22,16 mm"
                Q(os, "ICWOpSetup3").SetMillSetUpOrigin CW_OPSETUP_ORIGIN_TOP_CENTRE, "", 0#, 0#, 0#
                Err.Clear
                Set op = PfOperation(os, pocket, "pocket", Array(CW_OP_ROUGH_MILL, CWOPER_ROUGH_MILL))
                PfObject "a rough mill operation", op, "ICWOperation,ICWMillOperation3,ICWRghMillOp,ICWObject"
                If Not op Is Nothing Then
                    Set nc = Q(op, "ICWMillOperation3").IGetNCParam()
                    PfObject "its NC parameters", nc, "ICWNCParam4"
                    If Not nc Is Nothing Then
                        v = "": v = Num(Q(nc, "ICWNCParam4").GetSpndlSpeed(), "0.##")
                        PfRead "ICWNCParam4.GetSpndlSpeed", v, "the TechDB's spindle speed"
                        v = "": v = Num(Q(nc, "ICWNCParam4").XYFeed, "0.####")
                        PfRead "ICWNCParam4.XYFeed", v, "the TechDB's feed, in CAM units per minute"
                    End If
                    Set tool = Q(op, "ICWOperation").IGetTool()
                    If Not tool Is Nothing Then
                        v = "": v = "station " & CStr(Q(tool, "ICWTool").StnNo) & ", diameter " & Num(Q(tool, "ICWTool").CutDiameter, "0.####")
                        PfRead "ICWOperation.IGetTool", v, "the tool CAM chose"
                    End If
                    v = "": v = CStr(Q(op, "ICWRghMillOp").PocketMethod)
                    PfRead "ICWRghMillOp.PocketMethod", v, "CWPocketMethod_e, 9 = CW_ADAPTIVE_ROUGHING"
                End If
                Set op = PfOperation(os, perim, "contour", Array(CW_OP_CONTOUR_MILL, 1))
                PfObject "a contour mill operation", op, "ICWFinishMillOp3"
                If Not op Is Nothing And Not perim Is Nothing Then
                    Set tabs = Q(op, "ICWFinishMillOp3").IGetTabCuttingData(perim)
                    PfObject "its tab data", tabs, "ICWTabCuttingData"
                    v = "": v = Num(Q(op, "ICWMillOperation3").GetMachiningDepthValue(perim), "0.####")
                    PfRead "ICWMillOperation3.GetMachiningDepthValue", v, "the perimeter's depth in CAM units (15 mm part)"
                End If
                Set op = PfOperation(os, hole, "drill", Array(CW_OP_DRILL, 2))
                PfObject "a drill operation", op, "ICWDrillOp"
                If Not faceF Is Nothing Then
                    Set op = PfOperation(os, faceF, "face", Array(1, 20))
                    PfObject "a face mill operation", op, "ICWFaceMillOp"
                Else
                    PfLine "ICWFaceMillOp", "not reached", "no face feature on the plate (M10a's Setup2 makes one)"
                End If
                Err.Clear
                If False Then
                    Q(cwDoc, "ICWPartDoc2").GenerateToolpath
                    PfLine "ICWPartDoc2.GenerateToolpath", IIf(Err.Number = 0, "ok", "error"), "the operations above, with the TechDB's tools" & PfErr()
                Else
                    PfLine "ICWPartDoc2.GenerateToolpath", "not reached", "the self-test makes no toolpaths (the recipes do)"
                End If
            End If
        End If
    End If
    For Each k In Array("ICWAdv3xRghMillOp", "ICWAdvanceRoughParam", "ICWRoughPatternParam", "ICWAdv3xPatternProjectOp", "ICWAdvancePatternProjectParam", "ICWAdv3xStepoverOp", "ICWAdvanceStepOverParam")
        PfLine CStr(k), "not reached", "3-axis operations need the dome (M07..M09); their recipes log each member"
    Next k
Finish:
    On Error Resume Next
    ReleaseCam
    CloseRecipeDoc
    Err.Clear
    AppendLog "preflight", "end", "self-test done in " & Format$(Timer - t0, "0.0") & " s; the throw-away plate was closed without saving"
    currentId = "setup"
    camScale = 1
    qMisses = ""
    Exit Sub
Broke:
    AppendLog "preflight", "error", stepLabel & ": " & ErrText(Err.Number, Err.Description) & "; the recipes still run"
    Resume Finish
End Sub

Private Function PfOperation(ByVal os As Object, ByVal feat As Object, ByVal opKind As String, ByVal types As Variant) As Object
    ' Field run 2026-12-01: inserting an operation here crashed SolidWorks, so the self-test no longer adds operations; the
    ' recipes do, behind the crash guard, and their log lines say which way worked.
    PfLine "insert " & opKind, "not run", "the self-test adds no operations (InsertOperation crashed SolidWorks in the field); the recipes log it"
End Function

Private Sub PfObject(ByVal what As String, ByVal obj As Object, ByVal ifaces As String)
    ' One line per interface (QueryInterface), then one per member the recipes call through it (GetIDsOfNames).
    Dim iface As Variant, view As Object, hr As Long, pair As Variant, nm As String, want As Long, got As Long, h As Long, dflt As Long, d As Long
    On Error Resume Next
    For Each iface In Split(ifaces, ",")
        If obj Is Nothing Then
            PfLine CStr(iface), "not reached", "no " & what
        Else
            Set view = QView(obj, CStr(iface), hr)
            If hr <> 0 Then
                PfLine CStr(iface), "missing", "QueryInterface on " & what & " refused, HRESULT 0x" & Right$("00000000" & Hex$(hr), 8)
            Else
                PfLine CStr(iface), "ok", "QueryInterface on " & what & IIf(ObjPtr(view) = ObjPtr(obj), " (the same pointer as the default interface)", " (its own pointer)")
                For Each pair In Split(PfMembers(CStr(iface)), ",")
                    If Len(pair) > 0 Then
                        nm = Split(pair, "=")(0)
                        want = CLng(Split(pair, "=")(1))
                        h = DispIdOf(view, nm, got)
                        If h = 0 And got = want Then
                            PfLine CStr(iface) & "." & nm, "ok", "dispid " & CStr(got)
                        ElseIf h = 0 Then
                            PfLine CStr(iface) & "." & nm, "error", "dispid " & CStr(got) & ", the listing says " & CStr(want)
                        Else
                            dflt = DispIdOf(obj, nm, d)
                            PfLine CStr(iface) & "." & nm, "missing", "GetIDsOfNames HRESULT 0x" & Right$("00000000" & Hex$(h), 8) & _
                                IIf(dflt = 0, "; the default interface knows it as dispid " & CStr(d), "; the default interface does not know it either")
                        End If
                    End If
                Next pair
            End If
        End If
    Next iface
    Err.Clear
End Sub

Private Function PfMembers(ByVal iface As String) As String
    ' Every member the recipes call, per interface, with its DISPID from the type-library listing (Name=dispid).
    Select Case iface
        Case "ICWAdv3xPatternProjectOp": PfMembers = "IGetPatternProjectParam=7"
        Case "ICWAdv3xRghMillOp": PfMembers = "IGetAreaClearanceParam=2,IGetPatternParam=7"
        Case "ICWAdv3xStepoverOp": PfMembers = "IGetStepOverAdvanceParam=4"
        Case "ICWAdvancePatternProjectParam": PfMembers = "CutAmount=8,CutAngle=2,PatternType=1,XYStepoverMethod=3"
        Case "ICWAdvanceRoughParam": PfMembers = "CutAmount=9,MaxCutAmount=16,XYAllowance=1,ZAllowance=2"
        Case "ICWAdvanceStepOverParam": PfMembers = "ConstantCutAmt=30,CutAmount=25,Method=4,VISIStepoverMethod=29"
        Case "ICWApp5": PfMembers = "ActiveDocEMF=4,ActiveDocGOP=5,ActiveDocGTP=6,GetMachines=22,GetServicePack=37,GetUseDocumentUnit=67,GetVersion=38,GetWorkpieceMaterials=65,IGetActiveDoc=1,IGetEventNotifier=7,IsBackgroundProcessForGTPOver=57,RebuildActiveDocForCAMData=39,RebuildActiveDocForCAMData2=46,SilentMode=35,SuppressProgressMessages=53,UseDocumentUnit=66"
        Case "ICWBaseOpSetup": PfMembers = "Axis=2,GetSetupName=14,GetSetupOriginInFCSSpace=13,IGetEnumOperations=1,OpSetupName=20,SetSetupName=28"
        Case "ICWBaseSetup": PfMembers = "Axis=5,IGetEnumFeatures=1,IGetEnumOperations=2,IsReverseDirection=10"
        Case "ICWCounterSinkTool2": PfMembers = "CsinkAngle=2,ShankDia=1"
        Case "ICWDoc3": PfMembers = "CreateBoundingBoxWorkPiece2=28,ExtractMachinableFeatures=12,GetDocType=1,IGetDocUnits=45,IsPostingAllowed=53,SetDocUnits=41,SetEMFFeatTypeOptions=7,SetMachine=13,SetMachine2=14"
        Case "ICWDrillOp": PfMembers = "DrillType=1,SetPeckingAmt=2"
        Case "ICWDrillTool": PfMembers = "CutDia=13,EffectiveLength=4,ShankDia=1,TipAngle=2,TotalLength=5"
        Case "ICWEventGenerator": PfMembers = "SetResponse=2"
        Case "ICWFaceMillOp": PfMembers = "SetMaxStepOver=4"
        Case "ICWFeature": PfMembers = "FeatureName=19,GenerateOpPlan=3,GetOperationList=9,InsertOperation=10"
        Case "ICWFinishMillOp3": PfMembers = "FirstDepthCut=11,IGetTabCuttingData=149,MaxDepthCut=12,SetChamferLength=89,SetIsChamferMachining=87,TabCutting=147,TabCuttingApplyToAll=148"
        Case "ICWMachine5": PfMembers = "DeleteFeatureSetup=30,DeleteOperationByName=47,DeleteOperationSetup=31,GetController=12,GetPostProcessorList=52,IGetEnumOpSetups=3,IGetEnumSetups=2,IGetToolcrib=1,IGetWorkpiece=5,MachType=4,SetController=13,SetController2=46"
        Case "ICWMillFeature": PfMembers = "IsPartPerimeterFeature=52,VolumeType=8"
        Case "ICWMillMachine": PfMembers = "InsertMillOpSetup=31,InsertMillSetup=14,InsertMillSetup2=32,Name=1"
        Case "ICWMillOperation3": PfMembers = "GetMachiningDepthValue=51,IGetNCParam=7,SetMachiningDepthValue=52,SetOverrideMachiningDepth=33,SetTool=8"
        Case "ICWMillTool": PfMembers = "EffCutlength=5,EndRadius=4,MillToolType=1,NoOfFlutes=7,OverallLen=6,ShankDia=3,ShoulderLength=8"
        Case "ICWMillWorkpiece": PfMembers = "DefineWorkpieceAsBoundingBox=4,GetBoundingBoxSize=10"
        Case "ICWNCParam4": PfMembers = "GetSpndlSpeed=7,GetZFeedrate2=50,SetLinkSFStatus=6,SetSpeedFeedMethod=49,SetSpndlSpeed=8,SetZFeedrate=2,XYFeed=23"
        Case "ICWObject": PfMembers = "GetName=1"
        Case "ICWOpSetup3": PfMembers = "GenerateToolpath=3,GetReferencePosition=6,GetTdbIdForDefaultOperation=39,IGetAllDefaultOperations=38,InsertOperation=1,InsertOperation2=40,InsertOperationWithTool2=37,PostProcess=4,SetMillSetUpOrigin=34,SetWorkpieceCornerAsOrigin=36"
        Case "ICWOperation": PfMembers = "AddFeature=3,AddTipLength=45,GetIsToolpathGenerated=28,GetName=16,IGetTool=2"
        Case "ICWPartDoc2": PfMembers = "GenerateToolpath=2,IGetMachine=1,PostProcess=3"
        Case "ICWRghMillOp": PfMembers = "DepthAllow=13,FirstDepthAmt=14,PocketMethod=1,SbsqDepthAmt=15,SetStepover=21,SideAllow=19"
        Case "ICWRoughPatternParam": PfMembers = "PatternType=1,SetMaxStepOver=14"
        Case "ICWSetup": PfMembers = "CreateMultiFaceFeature=12,InsertPerimeterFeature=5,RecognizeFeatures=10,RecognizeHoleFeatures=11"
        Case "ICWTabCuttingData": PfMembers = "DistBetwnTabs=4,MethodOfTabPos=5,NoOfTabs=3,TabLength=1,TabThickness=2"
        Case "ICWTool": PfMembers = "Comment=1,CutDiameter=4,Protrusion=9,StnNo=7,ToolType=5"
        Case "ICWToolcrib4": PfMembers = "AddNewTool=1,AddNewTool3=24,GetAllTools=13,SaveActiveToolCribAs=9"
    End Select
End Function

Private Sub PfLine(ByVal subject As String, ByVal state As String, ByVal detail As String)
    AppendLog "preflight", subject, state & IIf(Len(detail) > 0, " " & detail, "")
End Sub

Private Sub PfRead(ByVal member As String, ByVal value As String, ByVal meaning As String)
    ' A read-back; under On Error Resume Next a refused member leaves Err set and is logged as an error.
    If Err.Number <> 0 Then
        PfLine member, "error", ErrText(Err.Number, Err.Description)
        Err.Clear
    Else
        PfLine member, "ok", "= " & value & IIf(Len(meaning) > 0, " (" & meaning & ")", "")
    End If
End Sub

Private Function PfErr() As String
    ' The pending error, if any, for a preflight line (and clears it).
    If Err.Number <> 0 Then PfErr = "; " & ErrText(Err.Number, Err.Description)
    Err.Clear
End Function

' ---------------------------------------------------------------- save
Private Sub SavePartAndStep(ByVal id As String)
    Dim errors As Long, warnings As Long, ok As Boolean
    stepLabel = id & ": Save IModelDocExtension.SaveAs (.sldprt)": ok = doc.Extension.SaveAs(runFolder & "\" & OutName(id) & ".sldprt", 0, 1, Nothing, errors, warnings)
    If Not ok Then Err.Raise CHECK_ERR, , "SaveAs .sldprt failed (errors " & CStr(errors) & ")"
    stepLabel = id & ": Save IModelDocExtension.SaveAs (.step)": ok = doc.Extension.SaveAs(runFolder & "\" & OutName(id) & ".step", 0, 1, Nothing, errors, warnings)
    If Not ok Then Err.Raise CHECK_ERR, , "SaveAs .step failed (errors " & CStr(errors) & ")"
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
    ' Every text file in the folder (STEP, json, log, nc) is rewritten without the user name. The .sldprt files cannot be scrubbed.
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
' with COPY_ZIP_TO_DESKTOP, only the finished zip is copied to the Desktop as Windows resolves it, so it is easy to find and attach.
Private Function DesktopCopy(ByVal zipFile As String) As String
    Dim fs As Object, desk As String
    DesktopCopy = zipFile
    If Not COPY_ZIP_TO_DESKTOP Then
        AppendLog "setup", "zip", "Desktop copy: off by setting; the zip stays in the output folder"
        Exit Function
    End If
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
    total = CountStatus("ok") + CountStatus("ok-cam-plan") + CountStatus("failed") + CountStatus("not_scripted")
    counts = CStr(total) & " recipes: " & CStr(CountStatus("ok")) & " built with CAM, " & CStr(CountStatus("ok-cam-plan")) & " built with SOLIDWORKS CAM's own operation plan, " & CStr(CountStatus("failed")) & " failed, " & _
        CStr(CountStatus("not_scripted")) & " not scripted (details in FixtureBuilder-CAM.log)."
    If Len(overBudget) > 0 Then counts = counts & vbLf & "Stopped after 2 minutes and skipped: " & overBudget & "."
    counts = counts & vbLf & "The .sldprt files carry your SolidWorks user name; they are shared privately with us only."
    If zipMade Then
        FinishMessage = counts & vbLf & "Succeeded. Attach this file in the DM:" & vbLf & vbLf & sendPath
    Else
        FinishMessage = counts & vbLf & "The zip could not be made (see " & folder & "-zip-error.txt)." & vbLf & "Next: right-click this folder, choose Send to > Compressed (zipped) folder, and send that zip:" & vbLf & folder
    End If
End Function
