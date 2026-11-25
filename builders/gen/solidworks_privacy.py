"""The personal-path check shared by the SolidWorks builder macro and the launcher macro (one VBA text, two modules).

SolidWorks keeps the absolute path of every file a drawing or an assembly references inside the file itself. An output folder
under the person's profile (or a OneDrive folder) therefore puts their Windows user name, and sometimes their employer's name,
into every assembly and drawing in the zip. The default output root is C:\\Users\\Public\\Documents\\FixtureBuilder, and any folder
that would carry a personal path is refused before anything is built. The Python twin in emit_solidworks.py has the same rules and
the same message text; test_solidworks_privacy.py holds the two together.
"""

PERSONAL_PATH_VBA = r'''' ---------------------------------------------------------------- personal-path check
' SolidWorks stores the full path of every file an assembly or a drawing references inside that file, so an output folder under the
' person's profile (or a OneDrive folder) would put their user name into every file in the zip. Rules, in order, on the lower-cased
' path: inside %USERPROFILE%; a folder named %USERNAME% (a whole folder name, never a part of one); a folder whose name contains
' "onedrive"; a folder under \Users\<name> where <name> is not Public. Returns "" when the folder is neutral, else the refusal text.
Private Function EnvText(ByVal variable As String) As String
    Dim value As String
    value = Trim$(Environ$(variable))
    EnvText = value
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

Private Function PersonalPathRefusal(ByVal path As String, ByVal why As String) As String
    PersonalPathRefusal = "Output folder refused: " & path & vbLf & "It is not used because " & why & ". " & _
        "SolidWorks stores this folder's path inside every assembly and drawing it saves, so the files you send would show it. " & _
        "Choose a neutral folder instead, for example " & DefaultOutputRoot() & ". Nothing was built."
End Function

Private Function PersonalPathReason(ByVal path As String) As String
    Dim p As String, profile As String, user As String, parts As Variant, i As Long, why As String
    p = LCase$(Replace(Trim$(path), "/", "\"))
    Do While Len(p) > 0 And Right$(p, 1) = "\"
        p = Left$(p, Len(p) - 1)
    Loop
    profile = LCase$(Replace(EnvText("USERPROFILE"), "/", "\"))
    Do While Len(profile) > 0 And Right$(profile, 1) = "\"
        profile = Left$(profile, Len(profile) - 1)
    Loop
    user = LCase$(EnvText("USERNAME"))
    parts = Split(p, "\")
    If Len(profile) > 0 Then
        If p = profile Or Left$(p, Len(profile) + 1) = profile & "\" Then why = "it is inside your user profile folder"
    End If
    If Len(why) = 0 And Len(user) > 0 Then
        For i = 0 To UBound(parts)
            If parts(i) = user Then why = "a folder in its path is named after your Windows user name"
        Next i
    End If
    If Len(why) = 0 Then
        For i = 0 To UBound(parts)
            If InStr(parts(i), "onedrive") > 0 Then why = "a folder in its path is a OneDrive folder"
        Next i
    End If
    If Len(why) = 0 Then
        For i = 0 To UBound(parts) - 1
            If parts(i) = "users" And Len(parts(i + 1)) > 0 And parts(i + 1) <> "public" Then why = "it is inside the personal folder of a Windows user (a Users\<name> folder)"
        Next i
    End If
    If Len(why) = 0 Then
        PersonalPathReason = ""
    Else
        PersonalPathReason = PersonalPathRefusal(Trim$(path), why)
    End If
End Function
'''
