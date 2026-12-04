Attribute VB_Name = "CamApiProbe"
' CamApiProbe: lists the SOLIDWORKS CAM programming interface installed on this computer, from inside SolidWorks.
' No PowerShell, no terminal, no admin rights. It reads names only and changes nothing.
' Run: Tools > Macro > New, save as CamApiProbe.swp, File > Import File > this .bas, then run CamApiProbe.main (F5 with the cursor in main).
' It writes SolidWorksCAM-API.txt to your Desktop (Public Documents\FixtureBuilder if the Desktop cannot be written), selects it in Explorer and says when it is done.
' How: Windows' own type-library reader (oleaut32 ITypeLib/ITypeInfo, called through DispCallFunc) on every registered type library
' whose name or file mentions CAM, plus the type library behind each SolidWorks CAM add-in object (ISldWorks.GetAddInObject).
' User and computer names are stripped from the text before it is written.
Option Explicit

Private Const PROBE_VERSION As String = "2026.12.01.3-macro"
Private Const MATCH_WORDS As String = "CAM|CAMWorks|TechDB|CWApp|CWAddin"
' Library names that contain the match words by chance (case-sensitive match already skips "Camera").
Private Const SKIP_WORDS As String = "CAMERA|WEBCAM"

#If Win64 Then
Private Const PTR_SIZE As Long = 8
Private Const TA_TYPEKIND As Long = 44
Private Const TA_CFUNCS As Long = 48
Private Const TA_CVARS As Long = 50
Private Const TA_CIMPL As Long = 52
Private Const TA_FLAGS As Long = 58
Private Const TA_ALIAS As Long = 64
Private Const FD_PARAMS As Long = 16
Private Const FD_INVKIND As Long = 28
Private Const FD_CPARAMS As Long = 36
Private Const FD_CPARAMSOPT As Long = 38
Private Const FD_RET As Long = 48
Private Const FD_FLAGS As Long = 80
Private Const ED_SIZE As Long = 32
Private Const ED_PFLAGS As Long = 24
Private Const VD_VALUE As Long = 16
Private Const VD_ELEM As Long = 24
Private Const VD_KIND As Long = 60
#Else
Private Const PTR_SIZE As Long = 4
Private Const TA_TYPEKIND As Long = 40
Private Const TA_CFUNCS As Long = 44
Private Const TA_CVARS As Long = 46
Private Const TA_CIMPL As Long = 48
Private Const TA_FLAGS As Long = 54
Private Const TA_ALIAS As Long = 60
Private Const FD_PARAMS As Long = 8
Private Const FD_INVKIND As Long = 16
Private Const FD_CPARAMS As Long = 24
Private Const FD_CPARAMSOPT As Long = 26
Private Const FD_RET As Long = 32
Private Const FD_FLAGS As Long = 48
Private Const ED_SIZE As Long = 16
Private Const ED_PFLAGS As Long = 12
Private Const VD_VALUE As Long = 8
Private Const VD_ELEM As Long = 12
Private Const VD_KIND As Long = 32
#End If

Private Declare PtrSafe Function DispCallFunc Lib "oleaut32.dll" (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByRef prgvt As Integer, ByRef prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long
Private Declare PtrSafe Function LoadTypeLibEx Lib "oleaut32.dll" (ByVal szFile As LongPtr, ByVal regkind As Long, ByRef pptlib As LongPtr) As Long
Private Declare PtrSafe Function VariantCopy Lib "oleaut32.dll" (ByRef pvargDest As Variant, ByVal pvargSrc As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As LongPtr)
Private Declare PtrSafe Function RegOpenKeyExW Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As LongPtr) As Long
Private Declare PtrSafe Function RegEnumKeyExW Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal dwIndex As Long, ByVal lpName As LongPtr, ByRef lpcchName As Long, ByVal lpReserved As LongPtr, ByVal lpClass As LongPtr, ByVal lpcchClass As LongPtr, ByVal lpftLastWriteTime As LongPtr) As Long
Private Declare PtrSafe Function RegQueryValueExW Lib "advapi32.dll" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal lpReserved As LongPtr, ByRef lpType As Long, ByVal lpData As LongPtr, ByRef lpcbData As Long) As Long
Private Declare PtrSafe Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As LongPtr) As Long

Private Const HKCR As Long = &H80000000
Private Const HKLM As Long = &H80000002
Private Const KEY_READ As Long = &H20019

Private outLines As Collection
Private doneLibs As Object
Private libCount As Long
Private typeCount As Long
Private matchOverride As String

Public Sub main()
    RunProbe "", ""
End Sub

' Test entry (outside SolidWorks): another match list and output file.
Public Sub ProbeWith(ByVal words As String, ByVal outFile As String)
    RunProbe words, outFile
End Sub

' Test entry: where main would write the listing.
Public Function ProbeOutputPath() As String
    ProbeOutputPath = OutputPath()
End Function

Private Sub RunProbe(ByVal words As String, ByVal outFile As String)
    Dim swApp As Object, path As String, msg As String
    Set outLines = New Collection
    Set doneLibs = CreateObject("Scripting.Dictionary")
    libCount = 0: typeCount = 0
    matchOverride = words
    Emit "SOLIDWORKS CAM API listing, CamApiProbe " & PROBE_VERSION & ", " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
#If Win64 Then
    Emit "VBA 64-bit, match words: " & MatchList()
#Else
    Emit "VBA 32-bit, match words: " & MatchList()
#End If
    On Error Resume Next
    Set swApp = CallByName(Application, "SldWorks", VbGet)
    If Not swApp Is Nothing Then Emit "SolidWorks revision " & CStr(swApp.RevisionNumber())
    Err.Clear
    On Error GoTo 0

    Emit ""
    Emit "##### 1. SolidWorks add-ins (HKLM\SOFTWARE\SolidWorks\AddIns)"
    AddInsSection swApp

    Emit ""
    Emit "##### 2. Registered type libraries that mention CAM (HKEY_CLASSES_ROOT\TypeLib)"
    RegisteredLibsSection

    Emit ""
    Emit "end of listing: " & CStr(libCount) & " type libraries, " & CStr(typeCount) & " types"

    path = outFile
    If Len(path) = 0 Then path = OutputPath()
    WriteLines path
    If libCount = 0 Then
        msg = "Done, but no SOLIDWORKS CAM type library was found (is the SOLIDWORKS CAM add-in installed and ticked under Tools > Add-Ins?)." & vbLf & _
            "Attach this file in the DM anyway; it says what was checked:" & vbLf & vbLf & path
    Else
        msg = "Done. " & CStr(libCount) & " type libraries, " & CStr(typeCount) & " types listed." & vbLf & "Attach this file in the DM:" & vbLf & vbLf & path
    End If
    If Len(outFile) = 0 Then
        On Error Resume Next
        CreateObject("WScript.Shell").Run "explorer.exe /select,""" & path & """", 1, False
        On Error GoTo 0
        MsgBox msg, vbInformation, "CamApiProbe"
    Else
        Debug.Print msg
    End If
End Sub

Private Function MatchList() As String
    If Len(matchOverride) > 0 Then MatchList = matchOverride Else MatchList = MATCH_WORDS
End Function

Private Function Matches(ByVal text As String) As Boolean
    Dim w As Variant
    For Each w In Split(SKIP_WORDS, "|")
        If InStr(1, text, CStr(w), vbTextCompare) > 0 Then Exit Function
    Next w
    For Each w In Split(MatchList(), "|")
        If Len(w) > 0 Then
            If InStr(1, text, CStr(w), vbBinaryCompare) > 0 Then
                Matches = True
                Exit Function
            End If
        End If
    Next w
End Function

' ---------- output ----------

Private Sub Emit(ByVal s As String)
    outLines.Add s
End Sub

Private Function Scrub(ByVal s As String) As String
    Dim v As String, p As Long, q As Long
    v = Environ$("USERPROFILE")
    If Len(v) > 3 Then s = Replace(s, v, "<user folder>", , , vbTextCompare)
    p = InStr(1, s, ":\Users\", vbTextCompare)
    Do While p > 0
        q = p + 8
        Do While q <= Len(s)
            If InStr("\ """, Mid$(s, q, 1)) > 0 Then Exit Do
            q = q + 1
        Loop
        If LCase$(Mid$(s, p + 8, q - p - 8)) <> "public" Then s = Left$(s, p - 2) & "<user folder>" & Mid$(s, q)
        p = InStr(p + 1, s, ":\Users\", vbTextCompare)
    Loop
    v = Environ$("USERNAME")
    If Len(v) >= 3 Then s = Replace(s, v, "<user>", , , vbTextCompare)
    v = Environ$("COMPUTERNAME")
    If Len(v) >= 3 Then s = Replace(s, v, "<computer>", , , vbTextCompare)
    Scrub = s
End Function

Private Sub WriteLines(ByVal path As String)
    Dim fs As Object, ts As Object, s As Variant
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set ts = fs.CreateTextFile(path, True, True)
    For Each s In outLines
        ts.WriteLine Scrub(CStr(s))
    Next s
    ts.Close
End Sub

' The Desktop as Windows resolves it (it follows OneDrive or a moved Desktop); the shared Public Documents\FixtureBuilder
' folder only when the Desktop cannot be written.
Private Function OutputPath() As String
    Dim fs As Object, desk As String, folder As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    desk = CreateObject("WScript.Shell").SpecialFolders("Desktop")
    If Len(desk) = 0 Then desk = CreateObject("Shell.Application").Namespace(0).Self.Path
    On Error GoTo 0
    If Len(desk) > 0 Then
        If CanWrite(desk & "\SolidWorksCAM-API.txt") Then OutputPath = desk & "\SolidWorksCAM-API.txt": Exit Function
    End If
    folder = Environ$("PUBLIC")
    If Len(folder) = 0 Then folder = "C:\Users\Public"
    folder = folder & "\Documents\FixtureBuilder"
    On Error Resume Next
    If Not fs.FolderExists(fs.GetParentFolderName(folder)) Then fs.CreateFolder fs.GetParentFolderName(folder)
    If Not fs.FolderExists(folder) Then fs.CreateFolder folder
    On Error GoTo 0
    OutputPath = folder & "\SolidWorksCAM-API.txt"
End Function

Private Function CanWrite(ByVal path As String) As Boolean
    Dim fs As Object, ts As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    Set ts = fs.CreateTextFile(path, True, True)
    If Err.Number = 0 And Not ts Is Nothing Then
        ts.Close
        CanWrite = True
    End If
    Err.Clear
End Function

' ---------- registry ----------

Private Function RegOpen(ByVal root As Long, ByVal subKey As String) As LongPtr
    Dim h As LongPtr
    If RegOpenKeyExW(CLngPtr(root), StrPtr(subKey), 0, KEY_READ, h) = 0 Then RegOpen = h
End Function

Private Function RegSubKeys(ByVal h As LongPtr) As Collection
    Dim c As New Collection, i As Long, buf As String, n As Long
    Do
        buf = String$(512, vbNullChar)
        n = 512
        If RegEnumKeyExW(h, i, StrPtr(buf), n, 0, 0, 0, 0) <> 0 Then Exit Do
        c.Add Left$(buf, n)
        i = i + 1
    Loop
    Set RegSubKeys = c
End Function

Private Function RegString(ByVal root As Long, ByVal subKey As String, ByVal valueName As String) As String
    Dim h As LongPtr, t As Long, n As Long, buf As String, r As Long
    h = RegOpen(root, subKey)
    If h = 0 Then Exit Function
    n = 2048
    buf = String$(1024, vbNullChar)
    If Len(valueName) = 0 Then
        r = RegQueryValueExW(h, 0, 0, t, StrPtr(buf), n)
    Else
        r = RegQueryValueExW(h, StrPtr(valueName), 0, t, StrPtr(buf), n)
    End If
    RegCloseKey h
    If r <> 0 Or (t <> 1 And t <> 2) Then Exit Function
    buf = Left$(buf, n \ 2)
    If InStr(buf, vbNullChar) > 0 Then buf = Left$(buf, InStr(buf, vbNullChar) - 1)
    If t = 2 Then buf = ExpandEnv(buf)
    RegString = buf
End Function

Private Function ExpandEnv(ByVal s As String) As String
    Dim p As Long, q As Long, nm As String
    p = InStr(s, "%")
    Do While p > 0
        q = InStr(p + 1, s, "%")
        If q = 0 Then Exit Do
        nm = Mid$(s, p + 1, q - p - 1)
        s = Left$(s, p - 1) & Environ$(nm) & Mid$(s, q + 1)
        p = InStr(p + 1, s, "%")
    Loop
    ExpandEnv = s
End Function

' ---------- sections ----------

Private Sub AddInsSection(ByVal swApp As Object)
    Dim h As LongPtr, keys As Collection, k As Variant, title As String, desc As String, obj As Object, found As Long
    h = RegOpen(HKLM, "SOFTWARE\SolidWorks\AddIns")
    If h = 0 Then Emit "  (no SolidWorks add-in key on this computer)": Exit Sub
    Set keys = RegSubKeys(h)
    RegCloseKey h
    For Each k In keys
        title = RegString(HKLM, "SOFTWARE\SolidWorks\AddIns\" & k, "Title")
        desc = RegString(HKLM, "SOFTWARE\SolidWorks\AddIns\" & k, "Description")
        If Matches(title & " " & desc) Then
            found = found + 1
            Emit "add-in " & CStr(k) & " title '" & title & "' progid '" & RegString(HKCR, "CLSID\" & k & "\ProgID", "") & _
                "' server '" & FileLeaf(RegString(HKCR, "CLSID\" & k & "\InprocServer32", "")) & "'"
            If Not swApp Is Nothing Then
                Set obj = Nothing
                On Error Resume Next
                Set obj = swApp.GetAddInObject(CStr(k))
                On Error GoTo 0
                If obj Is Nothing Then
                    Emit "  GetAddInObject: nothing (add-in not loaded, or it exposes no object)"
                Else
                    Emit "  GetAddInObject: object of type " & TypeName(obj)
                    DumpObjectLib obj, "add-in object " & CStr(k)
                End If
            End If
        End If
    Next k
    If found = 0 Then Emit "  (no add-in title mentions CAM)"
End Sub

Private Sub RegisteredLibsSection()
    Dim h As LongPtr, guids As Collection, g As Variant, vers As Collection, v As Variant, hv As LongPtr
    Dim desc As String, file As String, ptl As LongPtr, hr As Long
    h = RegOpen(HKCR, "TypeLib")
    If h = 0 Then Emit "  (cannot read HKEY_CLASSES_ROOT\TypeLib)": Exit Sub
    Set guids = RegSubKeys(h)
    RegCloseKey h
    For Each g In guids
        hv = RegOpen(HKCR, "TypeLib\" & g)
        If hv <> 0 Then
            Set vers = RegSubKeys(hv)
            RegCloseKey hv
            For Each v In vers
                desc = RegString(HKCR, "TypeLib\" & g & "\" & v, "")
                file = RegString(HKCR, "TypeLib\" & g & "\" & v & "\0\win64", "")
                If Len(file) = 0 Then file = RegString(HKCR, "TypeLib\" & g & "\" & v & "\0\win32", "")
                If Matches(desc & " " & FileLeaf(file)) And Len(file) > 0 Then
                    Emit ""
                    Emit "=== type library " & CStr(g) & " version " & CStr(v) & ": " & desc & " (" & FileLeaf(file) & ")"
                    ptl = 0
                    hr = LoadTypeLibEx(StrPtr(file), 2, ptl)
                    If hr <> 0 Or ptl = 0 Then
                        Emit "  could not load: HRESULT " & Hex$(hr)
                    Else
                        DumpTypeLib ptl
                        Release ptl
                    End If
                End If
            Next v
        End If
    Next g
End Sub

Private Function FileLeaf(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "\")
    FileLeaf = Mid$(path, p + 1)
End Function

' ---------- COM vtable calls ----------

Private Function VCall(ByVal obj As LongPtr, ByVal index As Long, ParamArray args() As Variant) As Long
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

Private Sub Release(ByVal obj As LongPtr)
    If obj <> 0 Then VCall obj, 2
End Sub

Private Function RPtr(ByVal addr As LongPtr) As LongPtr
    Dim r As LongPtr
    CopyMemory r, ByVal addr, PTR_SIZE
    RPtr = r
End Function

Private Function RLong(ByVal addr As LongPtr) As Long
    Dim r As Long
    CopyMemory r, ByVal addr, 4
    RLong = r
End Function

Private Function RInt(ByVal addr As LongPtr) As Integer
    Dim r As Integer
    CopyMemory r, ByVal addr, 2
    RInt = r
End Function

Private Function GuidText(ByVal addr As LongPtr) As String
    Dim b(0 To 15) As Byte, i As Long, s As String
    CopyMemory b(0), ByVal addr, 16
    s = Right$("0000000" & Hex$(RLong(addr)), 8) & "-" & Right$("000" & Hex$(RInt(addr + 4) And &HFFFF&), 4) & "-" & Right$("000" & Hex$(RInt(addr + 6) And &HFFFF&), 4) & "-"
    For i = 8 To 15
        s = s & Right$("0" & Hex$(b(i)), 2)
        If i = 9 Then s = s & "-"
    Next i
    GuidText = "{" & s & "}"
End Function

' ---------- type library walk ----------

Private Sub DumpObjectLib(ByVal obj As Object, ByVal source As String)
    Dim pti As LongPtr, ptl As LongPtr, idx As Long, n As Long, hr As Long
    hr = VCall(ObjPtr(obj), 3, VarPtr(n))
    If hr <> 0 Or n = 0 Then Emit "  the object has no type information": Exit Sub
    hr = VCall(ObjPtr(obj), 4, 0&, 0&, VarPtr(pti))
    If hr <> 0 Or pti = 0 Then Emit "  GetTypeInfo failed: " & Hex$(hr): Exit Sub
    Emit "  object interface: " & TypeInfoName(pti)
    hr = VCall(pti, 18, VarPtr(ptl), VarPtr(idx))
    If hr = 0 And ptl <> 0 Then
        Emit ""
        Emit "=== type library of " & source
        DumpTypeLib ptl
        Release ptl
    Else
        Emit "  no containing type library: " & Hex$(hr)
    End If
    Release pti
End Sub

Private Sub DumpTypeLib(ByVal ptl As LongPtr)
    Dim nm As String, dc As String, pla As LongPtr, key As String, n As Long, i As Long, pti As LongPtr
    If VCall(ptl, 7, VarPtr(pla)) = 0 And pla <> 0 Then
        key = GuidText(pla) & " " & CStr(RInt(pla + 24)) & "." & CStr(RInt(pla + 26))
        VCall ptl, 12, pla
    End If
    VCall ptl, 9, -1&, VarPtr(nm), VarPtr(dc), CLngPtr(0), CLngPtr(0)
    If Len(key) > 0 Then
        If doneLibs.Exists(key) Then Emit "  library " & nm & " " & key & " already listed above": Exit Sub
        doneLibs.Add key, True
    End If
    libCount = libCount + 1
    Emit "library " & nm & " " & key & IIf(Len(dc) > 0, "  -- " & dc, "")
    n = VCall(ptl, 3)
    For i = 0 To n - 1
        pti = 0
        If VCall(ptl, 4, i, VarPtr(pti)) = 0 And pti <> 0 Then
            DumpTypeInfo pti
            Release pti
        End If
    Next i
End Sub

Private Function TypeInfoName(ByVal pti As LongPtr) As String
    Dim nm As String
    VCall pti, 12, -1&, VarPtr(nm), CLngPtr(0), CLngPtr(0), CLngPtr(0)
    TypeInfoName = nm
End Function

Private Function MemberNames(ByVal pti As LongPtr, ByVal memid As Long, ByVal count As Long) As String()
    Dim names() As String, got As Long
    ReDim names(0 To count - 1)
    VCall pti, 7, memid, VarPtr(names(0)), count, VarPtr(got)
    MemberNames = names
End Function

Private Sub DumpTypeInfo(ByVal pti As LongPtr)
    Dim pta As LongPtr, kind As Long, nf As Long, nv As Long, ni As Long, i As Long, nm As String, dc As String
    Dim kinds As Variant, ln As String, href As Long, pti2 As LongPtr
    kinds = Array("enum", "record", "module", "interface", "dispinterface", "coclass", "alias", "union")
    If VCall(pti, 3, VarPtr(pta)) <> 0 Or pta = 0 Then Exit Sub
    kind = RLong(pta + TA_TYPEKIND)
    nf = RInt(pta + TA_CFUNCS)
    nv = RInt(pta + TA_CVARS)
    ni = RInt(pta + TA_CIMPL)
    VCall pti, 12, -1&, VarPtr(nm), VarPtr(dc), CLngPtr(0), CLngPtr(0)
    typeCount = typeCount + 1
    If kind >= 0 And kind <= 7 Then ln = kinds(kind) Else ln = "type"
    ln = ln & " " & nm & " " & GuidText(pta)
    If (RInt(pta + TA_FLAGS) And &H10) <> 0 Then ln = ln & " [hidden]"
    If (RInt(pta + TA_FLAGS) And &H40) <> 0 Then ln = ln & " [dual]"
    If Len(dc) > 0 Then ln = ln & "  -- " & dc
    Emit ""
    Emit ln
    If kind = 6 Then Emit "  = " & TypeDescName(pti, pta + TA_ALIAS)
    For i = 0 To ni - 1
        href = 0: pti2 = 0
        If VCall(pti, 8, i, VarPtr(href)) = 0 Then
            If VCall(pti, 14, href, VarPtr(pti2)) = 0 And pti2 <> 0 Then
                Emit "  " & IIf(kind = 5, "implements ", "inherits ") & TypeInfoName(pti2)
                Release pti2
            End If
        End If
    Next i
    For i = 0 To nf - 1
        DumpFunc pti, i
    Next i
    For i = 0 To nv - 1
        DumpVar pti, i
    Next i
    VCall pti, 19, pta
End Sub

Private Sub DumpFunc(ByVal pti As LongPtr, ByVal index As Long)
    Dim pfd As LongPtr, memid As Long, invk As Long, np As Long, nOpt As Long, names() As String, j As Long
    Dim ps As String, ped As LongPtr, fl As Long, pre As String, ln As String, pn As String
    If VCall(pti, 5, index, VarPtr(pfd)) <> 0 Or pfd = 0 Then Exit Sub
    memid = RLong(pfd)
    invk = RLong(pfd + FD_INVKIND)
    np = RInt(pfd + FD_CPARAMS)
    nOpt = RInt(pfd + FD_CPARAMSOPT)
    names = MemberNames(pti, memid, np + 1)
    Select Case names(0)
        Case "QueryInterface", "AddRef", "Release", "GetTypeInfoCount", "GetTypeInfo", "GetIDsOfNames", "Invoke"
            VCall pti, 20, pfd
            Exit Sub
    End Select
    For j = 0 To np - 1
        ped = RPtr(pfd + FD_PARAMS) + CLngPtr(j) * ED_SIZE
        fl = RInt(ped + ED_PFLAGS) And &HFFFF&
        pre = ""
        If (fl And 2) <> 0 Then pre = pre & "[out] "
        If (fl And 8) <> 0 Then pre = pre & "[retval] "
        If (fl And 16) <> 0 Or j >= np - nOpt Then pre = pre & "[opt] "
        If Len(ps) > 0 Then ps = ps & ", "
        pn = names(j + 1)
        If Len(pn) = 0 Then pn = "p" & CStr(j + 1)
        ps = ps & pre & TypeDescName(pti, ped) & " " & pn
    Next j
    Select Case invk
        Case 2: ln = "  get "
        Case 4: ln = "  let "
        Case 8: ln = "  set "
        Case Else: ln = "  method "
    End Select
    ln = ln & names(0) & "(" & ps & ") As " & TypeDescName(pti, pfd + FD_RET) & "  [id " & CStr(memid) & "]"
    If (RInt(pfd + FD_FLAGS) And &H40) <> 0 Then ln = ln & " [hidden]"
    Emit ln
    VCall pti, 20, pfd
End Sub

Private Sub DumpVar(ByVal pti As LongPtr, ByVal index As Long)
    Dim pvd As LongPtr, memid As Long, names() As String, cval As Variant, kind As Long, txt As String
    If VCall(pti, 6, index, VarPtr(pvd)) <> 0 Or pvd = 0 Then Exit Sub
    memid = RLong(pvd)
    names = MemberNames(pti, memid, 1)
    kind = RLong(pvd + VD_KIND)
    If kind = 2 Then
        VariantCopy cval, RPtr(pvd + VD_VALUE)
        On Error Resume Next
        txt = CStr(cval)
        On Error GoTo 0
        Emit "  " & names(0) & " = " & txt
    Else
        Emit "  field " & names(0) & " As " & TypeDescName(pti, pvd + VD_ELEM) & "  [id " & CStr(memid) & "]"
    End If
    VCall pti, 21, pvd
End Sub

Private Function TypeDescName(ByVal pti As LongPtr, ByVal ptd As LongPtr) As String
    Dim vt As Integer, pti2 As LongPtr, href As Long
    vt = RInt(ptd + PTR_SIZE)
    Select Case vt
        Case 26: TypeDescName = TypeDescName(pti, RPtr(ptd)) & "*"
        Case 27: TypeDescName = TypeDescName(pti, RPtr(ptd)) & "()"
        Case 28: TypeDescName = TypeDescName(pti, RPtr(ptd)) & "[]"
        Case 29
            href = RLong(ptd)
            If VCall(pti, 14, href, VarPtr(pti2)) = 0 And pti2 <> 0 Then
                TypeDescName = TypeInfoName(pti2)
                Release pti2
            Else
                TypeDescName = "UserDefined"
            End If
        Case Else: TypeDescName = VtName(vt)
    End Select
End Function

Private Function VtName(ByVal vt As Integer) As String
    Select Case vt
        Case 0: VtName = "Empty"
        Case 2: VtName = "Integer"
        Case 3: VtName = "Long"
        Case 4: VtName = "Single"
        Case 5: VtName = "Double"
        Case 6: VtName = "Currency"
        Case 7: VtName = "Date"
        Case 8: VtName = "String"
        Case 9: VtName = "Object"
        Case 10: VtName = "SCODE"
        Case 11: VtName = "Boolean"
        Case 12: VtName = "Variant"
        Case 13: VtName = "IUnknown"
        Case 14: VtName = "Decimal"
        Case 16: VtName = "SByte"
        Case 17: VtName = "Byte"
        Case 18: VtName = "UShort"
        Case 19: VtName = "ULong"
        Case 20: VtName = "LongLong"
        Case 21: VtName = "ULongLong"
        Case 22: VtName = "Int"
        Case 23: VtName = "UInt"
        Case 24: VtName = "Void"
        Case 25: VtName = "HRESULT"
        Case 30: VtName = "LPSTR"
        Case 31: VtName = "LPWSTR"
        Case Else: VtName = "vt" & CStr(vt)
    End Select
End Function
