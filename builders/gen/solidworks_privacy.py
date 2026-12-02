"""The personal-path check shared by the SolidWorks builder macro and the launcher macro (one VBA text, two modules).

SolidWorks keeps the absolute path of every file a drawing or an assembly references inside the file itself. An output folder
under the person's profile (or a OneDrive folder) therefore puts their Windows user name, and sometimes their employer's name,
into every assembly and drawing in the zip. The default output root is C:\\Users\\Public\\Documents\\FixtureBuilder, and any folder
that would carry a personal path is refused before anything is built. The Python twin in emit_solidworks.py has the same rules and
the same message text; test_solidworks_privacy.py holds the two together.
"""

PERSONAL_PATH_VBA = r'''' ---------------------------------------------------------------- personal-path check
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
    On Error Resume Next
    If variable = "MYDOCUMENTS" Then
        value = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Else
        value = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%" & variable & "%")
        If value = "%" & variable & "%" Then value = ""
    End If
    If Err.Number <> 0 Then value = ""
    Err.Clear
    EnvText = Trim$(value)
End Function

Private Function DefaultOutputRoot() As String
    Dim pub As String, result As String
    pub = Replace(EnvText("PUBLIC"), "/", "\")
    Do While Len(pub) > 0 And Right$(pub, 1) = "\"
        pub = Left$(pub, Len(pub) - 1)
    Loop
    If Len(pub) = 0 Then
        result = "C:\FixtureBuilder"
    Else
        result = pub & "\Documents\FixtureBuilder"
    End If
    DefaultOutputRoot = result
End Function

Private Function UserNameNotice() As String
    UserNameNotice = "SolidWorks writes your Windows user name into each file it saves. We keep these native files private and publish only STEP and files we've checked clean; to keep your name out of the files entirely, run SolidWorks under a neutral Windows account."
End Function

Private Function NameInsideComponents(ByVal user As String) As Boolean
    ' A word-matched name: 3 or more characters and not a common word. It is matched wherever the characters on both sides are not ASCII
    ' letters or digits (the start of the text, a tab, a quote, a length byte, "-", "_" ...); any other name (and a shorter one) only as a
    ' whole path segment. The same for the user name, the profile folder's own name and the computer, domain and logon-server names.
    Dim inside As Boolean
    inside = (Len(user) >= 3)
    If InStr("|admin|user|users|owner|public|default|test|cad|work|data|home|the|and|pro|dev|lab|app|sys|doc|docs|temp|office|pc|laptop|desktop|", "|" & user & "|") > 0 Then inside = False
    NameInsideComponents = inside
End Function

Private Function IsAsciiAlnum(ByVal ch As String) As Boolean
    IsAsciiAlnum = (ch Like "[A-Za-z0-9]")
End Function

Private Function WordIn(ByVal text As String, ByVal needle As String) As Boolean
    ' The needle in the text with no ASCII letter or digit next to it (or the edge of the text): both already lower-cased.
    Dim pos As Long, before As String, after As String, found As Boolean
    If Len(needle) > 0 Then
        pos = InStr(1, text, needle, vbBinaryCompare)
        Do While pos > 0 And Not found
            before = ""
            after = ""
            If pos > 1 Then before = Mid$(text, pos - 1, 1)
            If pos + Len(needle) <= Len(text) Then after = Mid$(text, pos + Len(needle), 1)
            If (Len(before) = 0 Or Not IsAsciiAlnum(before)) And (Len(after) = 0 Or Not IsAsciiAlnum(after)) Then found = True
            pos = InStr(pos + 1, text, needle, vbBinaryCompare)
        Loop
    End If
    WordIn = found
End Function

Private Function SegmentMatches(ByVal part As String, ByVal needle As String) As Boolean
    Dim hit As Boolean
    If Len(needle) > 0 Then hit = (part = needle)
    If Len(needle) > 0 And Not hit Then
        If NameInsideComponents(needle) Then hit = WordIn(part, needle)
    End If
    SegmentMatches = hit
End Function

Private Function NormalPath(ByVal path As String) As String
    Dim p As String
    p = LCase$(Replace(Trim$(path), "/", "\"))
    Do While Len(p) > 0 And Right$(p, 1) = "\"
        p = Left$(p, Len(p) - 1)
    Loop
    NormalPath = p
End Function

Private Function LeafOf(ByVal normal As String) As String
    LeafOf = Mid$(normal, InStrRev(normal, "\") + 1)
End Function

Private Function UnderRoot(ByVal p As String, ByVal root As String) As Boolean
    Dim under As Boolean
    If Len(root) > 0 Then under = (p = root Or Left$(p, Len(root) + 1) = root & "\")
    UnderRoot = under
End Function

Private Function PersonalPathRefusal(ByVal what As String, ByVal why As String) As String
    PersonalPathRefusal = "The " & what & " was refused because " & why & ". " & _
        "SolidWorks stores this path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral one instead, for example " & DefaultOutputRoot() & " for the output folder. Nothing was built."
End Function

Private Function DriveRooted(ByVal path As String) As Boolean
    Dim t As String
    t = Trim$(path)
    DriveRooted = (Len(t) >= 3 And Mid$(t, 1, 1) Like "[A-Za-z]" And Mid$(t, 2, 1) = ":" And (Mid$(t, 3, 1) = "\" Or Mid$(t, 3, 1) = "/"))
End Function

Private Function PersonalWhy(ByVal path As String, ByVal identity As Boolean) As String
    ' With identity False (the default output root, the one folder the builder names itself) only the last two rules apply, so a user called
    ' Documents, Public or FixtureBuilder is not locked out of it. The first of these that applies, on the lower-cased path: inside %USERPROFILE%; inside a OneDrive folder or the redirected Documents
    ' folder; a folder that is, or (guarded names) contains, %USERNAME% or the profile folder's own name; a folder named after the computer,
    ' domain or logon server; a folder whose name contains "onedrive"; a UNC share; a Users\<name> folder that is not Public.
    Dim p As String, profile As String, parts As Variant, i As Long, k As Long, why As String
    Dim names(0 To 1) As String, machines(0 To 2) As String, roots(0 To 3) As String
    p = NormalPath(path)
    profile = NormalPath(EnvText("USERPROFILE"))
    names(0) = LCase$(EnvText("USERNAME"))
    names(1) = LeafOf(profile)
    machines(0) = LCase$(EnvText("COMPUTERNAME"))
    machines(1) = LCase$(EnvText("USERDOMAIN"))
    machines(2) = LCase$(Replace(EnvText("LOGONSERVER"), "\", ""))
    roots(0) = NormalPath(EnvText("OneDrive"))
    roots(1) = NormalPath(EnvText("OneDriveCommercial"))
    roots(2) = NormalPath(EnvText("OneDriveConsumer"))
    roots(3) = NormalPath(EnvText("MYDOCUMENTS"))
    parts = Split(p, "\")
    If identity Then
        If UnderRoot(p, profile) Then why = "it is inside your user profile folder"
    End If
    If Len(why) = 0 And identity Then
        For k = 0 To 3
            If UnderRoot(p, roots(k)) Then why = "it is inside your OneDrive or redirected Documents folder"
        Next k
    End If
    If Len(why) = 0 And identity Then
        For k = 0 To 1
            If Len(names(k)) > 0 Then
                For i = 0 To UBound(parts)
                    If SegmentMatches(CStr(parts(i)), names(k)) Then why = "a folder in its path contains your Windows user name"
                Next i
            End If
        Next k
    End If
    If Len(why) = 0 And identity Then
        For k = 0 To 2
            For i = 0 To UBound(parts)
                If SegmentMatches(CStr(parts(i)), machines(k)) Then why = "a folder in its path is named after this computer, its domain or its logon server"
            Next i
        Next k
    End If
    If Len(why) = 0 And identity Then
        For i = 0 To UBound(parts)
            If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
    If Len(why) = 0 And Left$(p, 2) = "\\" Then why = "it is on a network share (a \\server\share path)"
    If Len(why) = 0 Then
        For i = 0 To UBound(parts) - 1
            If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" And parts(i + 1) <> "default" And parts(i + 1) <> "all users" And parts(i + 1) <> "shared" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    ' Last, and for every folder (the default root too): a folder that is not a full path with a drive letter ("FixtureOut", "..\x",
    ' "%USERPROFILE%\x", which FileSystemObject does not expand) would resolve against SolidWorks' own current folder, which may be under the profile.
    If Len(why) = 0 Then
        If Not DriveRooted(path) Then why = "the folder must be a full path starting with a drive letter"
    End If
    PersonalWhy = why
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim why As String
    why = PersonalWhy(path, NormalPath(path) <> NormalPath(DefaultOutputRoot()))
    If Len(why) = 0 Then
        PersonalPathReason = ""
    Else
        PersonalPathReason = PersonalPathRefusal("output folder", why)
    End If
End Function

Private Function PersonalTemplateReason(ByVal kind As String, ByVal path As String) As String
    Dim why As String
    why = PersonalWhy(path, True)
    If Len(why) = 0 Then
        PersonalTemplateReason = ""
    Else
        PersonalTemplateReason = "The " & kind & " template SolidWorks would use was refused because " & why & ". " & _
            "A SolidWorks drawing stores the path of its sheet format and template, so the files you send would show it. " & _
            "In SolidWorks, under Tools > Options > Default Templates, choose a " & kind & " template in a neutral folder (for example the SolidWorks install folder or C:\ProgramData). Nothing was built."
    End If
End Function

Private Function EscapeRegex(ByVal text As String) As String
    Dim i As Long, ch As String, result As String
    For i = 1 To Len(text)
        ch = Mid$(text, i, 1)
        If InStr("\.+*?^$()[]{}|-", ch) > 0 Then result = result & "\"
        result = result & ch
    Next i
    EscapeRegex = result
End Function

Private Function RootPattern(ByVal root As String) As String
    ' A folder path as a pattern that also matches its doubled-backslash (JSON) and forward-slash forms.
    RootPattern = Replace(EscapeRegex(root), "\\", "[\\/]+")
End Function

Private Function CaseForms(ByVal word As String) As String
    ' The word as written, lower-cased and upper-cased, as one escaped alternation: VBScript's RegExp folds the case of ASCII letters only, so a
    ' Cyrillic or Greek name written in another case would be missed. LCase$ and UCase$ are Unicode-aware.
    CaseForms = "(?:" & EscapeRegex(word) & "|" & EscapeRegex(LCase$(word)) & "|" & EscapeRegex(UCase$(word)) & ")"
End Function

Private Function ScrubNeedle(ByVal regex As Object, ByVal text As String, ByVal needle As String, ByVal marker As String) As String
    ' A word-matched needle wherever no ASCII letter or digit is next to it (start of text, tab, quote ...); any other only as a whole folder name.
    Dim result As String
    result = text
    If Len(needle) > 0 Then
        If NameInsideComponents(LCase$(needle)) Then
            regex.Pattern = "(^|[^A-Za-z0-9])" & CaseForms(needle) & "(?=[^A-Za-z0-9]|$)"
            result = regex.Replace(result, "$1" & marker)
        Else
            regex.Pattern = "([\\/])" & CaseForms(needle) & "(?=[.,;)]*(?:[\\/\s""'<>|:*?]|$))"
            result = regex.Replace(result, "$1" & marker)
        End If
    End If
    ScrubNeedle = result
End Function

Private Function PrivacyScrub(ByVal text As String) As String
    ' Every message a volunteer might screenshot, every log line and every text file in the output goes through this. In order: the tail
    ' of any path under \Users\<x> (x is not Public; a name with a space, an 8.3 name, a Dropbox (Company) folder: all of it, up to a
    ' quote, a line end, a tab or the sentence end) becomes <user>\<path>; the profile, OneDrive and Documents folders likewise; the
    ' Windows user name and the profile folder's own name (anywhere when guarded, else only as a whole folder name) become <user>; the
    ' computer, domain and logon server names (whole tokens, guarded) become <host>; a \\server\share prefix becomes <share>.
    Dim regex As Object, result As String, roots(0 To 4) As String, names(0 To 1) As String, machines(0 To 2) As String
    Dim k As Long, tailEnd As String, swap As String, exempt As String
    tailEnd = "(?=[.,;)]*(?:[""'\r\n<>|]|$))"
    exempt = "(?!(?:public|default|all users|shared)(?:[\\/""'\r\n<>|]|$))"
    result = text
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.IgnoreCase = True
    regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    result = regex.Replace(result, "$1<user>$2<path>")
    regex.Pattern = "([\\/]Users[\\/]+)" & exempt & "[^\\/""'\r\n<>|:*?]+?" & tailEnd
    result = regex.Replace(result, "$1<user>")
    roots(0) = EnvText("USERPROFILE")
    roots(1) = EnvText("OneDrive")
    roots(2) = EnvText("OneDriveCommercial")
    roots(3) = EnvText("MYDOCUMENTS")
    roots(4) = EnvText("OneDriveConsumer")
    For k = 0 To 4
        If Len(roots(k)) > 0 Then
            regex.Pattern = RootPattern(roots(k)) & "((?:\\\\|[\\/](?![""']))+)(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
            result = regex.Replace(result, "<user>$1<path>")
            regex.Pattern = RootPattern(roots(k))
            result = regex.Replace(result, "<user>")
        End If
    Next k
    names(0) = EnvText("USERNAME")
    names(1) = LeafOf(Replace(EnvText("USERPROFILE"), "/", "\"))
    ' The longer of the two first (jsmith.ACME before jsmith), so no part of the profile folder's name is left behind.
    If Len(names(1)) > Len(names(0)) Then
        swap = names(0)
        names(0) = names(1)
        names(1) = swap
    End If
    machines(0) = EnvText("COMPUTERNAME")
    machines(1) = EnvText("USERDOMAIN")
    machines(2) = Replace(EnvText("LOGONSERVER"), "\", "")
    For k = 0 To 1
        result = ScrubNeedle(regex, result, names(k), "<user>")
    Next k
    For k = 0 To 2
        result = ScrubNeedle(regex, result, machines(k), "<host>")
    Next k
    regex.Pattern = "(^|[^\\/\w:])(?:\\\\|//){1,2}[^\\/\s""'<>|:*?]+(?:\\\\|[\\/](?![""']))+(?:[^""'\r\n<>|\\]|\\\\|\\(?![""']))*"
    result = regex.Replace(result, "$1<share>")
    PrivacyScrub = result
End Function

Private Function BoxText(ByVal text As String, ByVal keepPath As String) As String
    ' The text of a finish box: everything goes through PrivacyScrub except the one path to the file to attach, which is shown whole because only
    ' this computer sees the box (the Desktop path carries the user name). Logs never use this: they get PrivacyScrub's text.
    Dim p As Long
    If Len(keepPath) > 0 Then p = InStr(1, text, keepPath, vbBinaryCompare)
    If p = 0 Then
        BoxText = PrivacyScrub(text)
    Else
        BoxText = PrivacyScrub(Left$(text, p - 1)) & keepPath & PrivacyScrub(Mid$(text, p + Len(keepPath)))
    End If
End Function
'''
