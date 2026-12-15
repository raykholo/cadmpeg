' The host: everything around the recipe loop, in VB so the same code runs from the program Solid Edge starts
' (FixtureBuilder-SolidEdge.exe, Tools > Macro) and from build_solidedge.ps1. It picks the build folder, checks what the
' run needs before recipe 1, runs one part or all recipes, sweeps the run folder for anything private, writes the zip
' with forward-slash names, and hands it over on the Desktop.
'
' Solid Edge stores the absolute path of every linked file inside assemblies, drawings and linked parts, STEP headers name
' the file they were written to, and Solid Edge's STEP translation logs quote full paths (measured on Solid Edge 2026,
' 2026-11-25). So the builder always builds in a neutral folder under C:\Users\Public, and nothing that names the person
' running it may reach the zip, the log or a message: a user folder (C:\Users\<name>, a share's \Users\<name>, a relocated
' profile, OneDrive or Documents folder), the Windows user name or the computer name inside a path.
Public Module SolidEdgeFixtureHost
    ' File removed by the sweep -> when it was last written (to find the recipe that wrote it).
    Public Dropped As New Dictionary(Of String, DateTime)(StringComparer.OrdinalIgnoreCase)
    Public Notes As New List(Of String)()
    Private ReadOnly CommonWords As String() = {"user", "users", "admin", "administrator", "owner", "guest", "test", "public", "default", "home", "work", "pc", "desktop", "windows", "cad", "design", "workgroup", "domain", "localhost"}
    Private Const UncPrefix As String = "(?<=^|[\s""'(=,;])\\\\[^\\/\s""'<>|]+\\[^\\/\s""'<>|]+"
    Private Const UncPrefixJson As String = "(?<="")\\\\\\\\[^\\/\s""'<>|]+\\\\[^\\/\s""'<>|]+"
    Private Const PathToken As String = "(?i)(?:[a-z]:)?(?:[\\/]{1,4}[^\\/:*?""<>|\r\n\x00]+)+"
    Private Const PathTail As String = "[^\\/:*?""<>|\r\n\x00]*(?:[\\/]{1,4}[^\\/:*?""<>|\r\n\x00]*)*"
    Private Const JsonValue As String = """(?:[^""\\]|\\.)*""(?!\s*:)"

    Public Function PublicRoot() As String
        Dim pub As String = Environment.GetEnvironmentVariable("PUBLIC")
        If String.IsNullOrEmpty(pub) Then pub = "C:\Users\Public"
        Return Path.Combine(pub, "FixtureOut")
    End Function
    ' The user name, when it is long and unusual enough to search for (not 'admin', 'user', 'owner' and the like).
    Public Function PrivateName() As String
        Dim n As String = If(Environment.GetEnvironmentVariable("USERNAME"), "")
        If n.Length >= 3 AndAlso Array.IndexOf(CommonWords, n.ToLowerInvariant()) < 0 Then Return n
        Return ""
    End Function
    ' Words that name the person or the computer, searched for inside paths (and as whole words in logs and messages): the
    ' user name, the profile folder's own name (often not the user name: 'jsmith.ACME'), the computer name, the domain and the
    ' logon server. Short or common words ('admin', 'WORKGROUP' and the like) are left alone.
    Public Function PrivateWords() As String()
        Dim words As New List(Of String)()
        Dim profile As String = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)
        For Each w As String In New String() {PrivateName(), If(profile = "", "", Path.GetFileName(profile.TrimEnd("\"c))), Environment.GetEnvironmentVariable("COMPUTERNAME"), Environment.GetEnvironmentVariable("USERDOMAIN"), If(Environment.GetEnvironmentVariable("LOGONSERVER"), "").TrimStart("\"c)}
            If String.IsNullOrEmpty(w) OrElse w.Length < 3 Then Continue For
            If Array.IndexOf(CommonWords, w.ToLowerInvariant()) >= 0 Then Continue For
            Dim known As Boolean = False
            For Each k As String In words
                If String.Equals(k, w, StringComparison.OrdinalIgnoreCase) Then known = True
            Next
            If Not known Then words.Add(w)
        Next
        Return words.ToArray()
    End Function
    ' The private words as whole words: not next to a letter or digit (start of file, a tab, '["', a binary length byte).
    Public Function NamePattern() As String
        Dim words As String() = PrivateWords()
        If words.Length = 0 Then Return ""
        Dim escaped As New List(Of String)()
        For Each w As String In words
            escaped.Add(System.Text.RegularExpressions.Regex.Escape(w))
        Next
        Return "(?i)(?<![a-z0-9])(?:" & String.Join("|", escaped.ToArray()) & ")(?![a-z0-9])"
    End Function
    ' The byte scan's pattern for the private words, the shared rule of builders/gen/privacy_runtime.py (privacy_patterns): an
    ' ASCII name of 4 or more characters is a whole word anywhere; a shorter one counts only with printable text around it, since
    ' three letters inside compressed or binary data are not a name (measured on Solid Edge 2026: D01e.pdf's FlateDecode stream
    ' held a 3-letter user name by chance on every export, between binary bytes); a name with other characters is matched as it
    ' is written. Logs and messages keep NamePattern, which hides a short name next to anything.
    Public Const ShortNameRule As String = "(?<=[\x20-\x7e]{3})(?<![a-z0-9])NAME(?![a-z0-9])(?=[\x20-\x7e\x00\r\n])"
    Public Function BytesNamePattern() As String
        Dim words As String() = PrivateWords()
        If words.Length = 0 Then Return ""
        Dim parts As New List(Of String)()
        For Each w As String In words
            Dim e As String = System.Text.RegularExpressions.Regex.Escape(w)
            Dim ascii As Boolean = True
            For Each c As Char In w
                If AscW(c) > 127 Then ascii = False
            Next
            If Not ascii Then
                parts.Add(e)
            ElseIf w.Length >= 4 Then
                parts.Add("(?<![a-z0-9])" & e & "(?![a-z0-9])")
            Else
                parts.Add(ShortNameRule.Replace("NAME", e))
            End If
        Next
        Return "(?i)(?:" & String.Join("|", parts.ToArray()) & ")"
    End Function
    ' A user folder becomes %USERPROFILE% and a \\server\share \\<server>\<share>, each with the rest of its path up to the end
    ' of the line, a quote or <>| ('...\Dropbox (Acme Corp). next', '...\My Part.x'). The private words become <private> inside
    ' any other path, and in JSON string values (never keys); outside JSON, everywhere.
    Public Function HidePrivatePath(ByVal text As String, ByVal json As Boolean) As String
        If text Is Nothing Then Return ""
        text = System.Text.RegularExpressions.Regex.Replace(text, SolidEdgeFixtureBuilder.PrivatePatternText() & PathTail, "%USERPROFILE%")
        text = System.Text.RegularExpressions.Regex.Replace(text, UncPrefix & PathTail, "\\<server>\<share>")
        text = System.Text.RegularExpressions.Regex.Replace(text, UncPrefixJson & PathTail, "\\\\<server>\\<share>")
        Dim names As String = NamePattern()
        If names <> "" Then
            Dim inner As System.Text.RegularExpressions.MatchEvaluator = Function(m As System.Text.RegularExpressions.Match) System.Text.RegularExpressions.Regex.Replace(m.Value, names, "<private>")
            text = System.Text.RegularExpressions.Regex.Replace(text, PathToken, inner)
            If json Then
                text = System.Text.RegularExpressions.Regex.Replace(text, JsonValue, inner)
            Else
                text = System.Text.RegularExpressions.Regex.Replace(text, names, "<private>")
            End If
        End If
        Return text
    End Function
    ' What is still private in scrubbed text ("" when nothing).
    Public Function TestPrivateText(ByVal text As String, ByVal json As Boolean) As String
        If System.Text.RegularExpressions.Regex.IsMatch(text, SolidEdgeFixtureBuilder.PrivatePatternText()) Then Return "a user folder path"
        For Each m As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(text, UncPrefix)
            If Not System.Text.RegularExpressions.Regex.IsMatch(m.Value, "^\\\\<server>\\<share>$", System.Text.RegularExpressions.RegexOptions.IgnoreCase) Then Return "a share path"
        Next
        Dim names As String = NamePattern()
        If names <> "" Then
            For Each m As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(text, PathToken)
                If System.Text.RegularExpressions.Regex.IsMatch(m.Value, names) Then Return "a user, computer or domain name in a path"
            Next
            If json Then
                For Each m As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(text, JsonValue)
                    If System.Text.RegularExpressions.Regex.IsMatch(m.Value, names) Then Return "a user, computer or domain name in a value"
                Next
            ElseIf System.Text.RegularExpressions.Regex.IsMatch(text, names) Then
                Return "a user, computer or domain name"
            End If
        End If
        Return ""
    End Function
    ' "" when the builder may build straight in this folder: under C:\Users\Public, naming no one.
    Public Function BuildFolderProblem(ByVal folder As String) As String
        Dim pub As String = Path.GetFullPath(Path.GetDirectoryName(PublicRoot())).TrimEnd("\"c) & "\"
        If Not (folder.TrimEnd("\"c) & "\").StartsWith(pub, StringComparison.OrdinalIgnoreCase) Then Return "it is not under " & pub.TrimEnd("\"c)
        If System.Text.RegularExpressions.Regex.IsMatch(folder, SolidEdgeFixtureBuilder.PrivatePatternText()) Then Return "it is inside a user folder"
        For Each n As String In PrivateWords()
            For Each part As String In folder.Split(New Char() {"\"c, "/"c})
                If part.IndexOf(n, StringComparison.OrdinalIgnoreCase) >= 0 Then Return "a folder in its path contains your user, computer or domain name"
            Next
        Next
        Return ""
    End Function
    ' Fail closed: delete (three tries), else empty the file. Either way it is left out of the zip.
    Public Sub RemovePrivateFile(ByVal file As String)
        Dim stamp As DateTime = DateTime.MinValue
        Try
            stamp = System.IO.File.GetLastWriteTimeUtc(file)
        Catch
        End Try
        Dropped(file) = stamp
        For i As Integer = 0 To 2
            Try
                System.IO.File.Delete(file)
            Catch
            End Try
            If Not System.IO.File.Exists(file) Then Return
            System.Threading.Thread.Sleep(300)
        Next
        Try
            System.IO.File.WriteAllBytes(file, New Byte() {})
        Catch
        End Try
    End Sub
    ' FILE_NAME keeps the bare file name; author, organization and authorization are emptied. A header that cannot be
    ' rewritten throws (the file is then removed). Solid Edge writes a /* comment */ before each field (measured on Solid
    ' Edge 2026, 2026-11-25), so blanks may be comments.
    Public Sub UpdateStepHeader(ByVal file As String)
        Dim latin As System.Text.Encoding = System.Text.Encoding.GetEncoding(28591)
        Dim text As String = latin.GetString(System.IO.File.ReadAllBytes(file))
        If text.IndexOf("FILE_NAME", StringComparison.OrdinalIgnoreCase) < 0 Then Return
        Dim s As String = "'(?:[^']|'')*'"
        Dim ws As String = "(?:\s|/\*[\s\S]*?\*/)*"
        Dim list As String = "\(" & ws & "(?:" & s & ws & ",?" & ws & ")*\)"
        Dim rx As String = "FILE_NAME" & ws & "\(" & ws & s & ws & "," & ws & "(" & s & ")" & ws & "," & ws & list & ws & "," & ws & list & ws & "," & ws & "(" & s & ")" & ws & "," & ws & "(" & s & ")" & ws & "," & ws & s & ws & "\)"
        Dim bare As String = Path.GetFileName(file).Replace("'", "''")
        Dim m As System.Text.RegularExpressions.Match = System.Text.RegularExpressions.Regex.Match(text, rx, System.Text.RegularExpressions.RegexOptions.IgnoreCase)
        If Not m.Success Then Throw New Exception("its STEP header could not be rewritten")
        Dim header As String = "FILE_NAME('" & bare & "'," & m.Groups(1).Value & ",(''),('')," & m.Groups(2).Value & "," & m.Groups(3).Value & ",'')"
        text = text.Substring(0, m.Index) & header & text.Substring(m.Index + m.Length)
        System.IO.File.WriteAllBytes(file, latin.GetBytes(text))
    End Sub
    Private Function Relative(ByVal run As String, ByVal full As String) As String
        Return full.Substring(run.TrimEnd("\"c).Length + 1)
    End Function
    ' Every file in the run folder, listed by a recipe or not. STEP headers are rewritten. Text (.log, .json, .txt, .dxf) is
    ' scrubbed in its own encoding and checked again; every file is byte-scanned. A file that still holds something private, or
    ' that cannot be read, rewritten or scanned, is removed.
    ' A drawing of several sheets exports one DXF per sheet into <id>-dxf and zips them as <id>.zip while the recipe runs,
    ' before the sheets are scrubbed. Live on the test machine (2026-12-04, D07a, 2 sheets) the sweep could not check that compressed copy
    ' and removed it, failing D07a. So the sweep skips such a zip, scrubs the sheet DXFs with every other file, and then
    ' writes the zip again from the scrubbed sheets.
    Private Function SheetFolderOf(ByVal zip As String) As String
        Return Path.Combine(Path.GetDirectoryName(zip), Path.GetFileNameWithoutExtension(zip) & "-dxf")
    End Function
    Public Sub PrivacySweep(ByVal run As String)
        Dim latin As System.Text.Encoding = System.Text.Encoding.GetEncoding(28591)
        Dim sheetZips As New List(Of String)()
        For Each full As String In Directory.GetFiles(run, "*", SearchOption.AllDirectories)
            Dim ext As String = Path.GetExtension(full).ToLowerInvariant()
            If ext = ".zip" AndAlso Directory.Exists(SheetFolderOf(full)) Then
                sheetZips.Add(full)
                Continue For
            End If
            Try
                If ext = ".step" OrElse ext = ".stp" Then UpdateStepHeader(full)
                Dim bytes As Byte() = System.IO.File.ReadAllBytes(full)
                If ext = ".log" OrElse ext = ".json" OrElse ext = ".txt" OrElse ext = ".dxf" Then
                    Dim json As Boolean = ext = ".json"
                    Dim enc As System.Text.Encoding = latin
                    Dim skip As Integer = 0
                    If bytes.Length >= 2 AndAlso bytes(0) = &HFF AndAlso bytes(1) = &HFE Then
                        enc = System.Text.Encoding.Unicode : skip = 2
                    ElseIf bytes.Length >= 3 AndAlso bytes(0) = &HEF AndAlso bytes(1) = &HBB AndAlso bytes(2) = &HBF Then
                        enc = System.Text.Encoding.UTF8 : skip = 3
                    End If
                    Dim text As String = enc.GetString(bytes, skip, bytes.Length - skip)
                    Dim clean As String = HidePrivatePath(text, json)
                    If clean <> text Then
                        Dim body As Byte() = enc.GetBytes(clean)
                        If skip > 0 Then
                            Dim pre As Byte() = enc.GetPreamble()
                            Dim joined(pre.Length + body.Length - 1) As Byte
                            Array.Copy(pre, joined, pre.Length)
                            Array.Copy(body, 0, joined, pre.Length, body.Length)
                            body = joined
                        End If
                        System.IO.File.WriteAllBytes(full, body)
                        bytes = System.IO.File.ReadAllBytes(full)
                    End If
                    Dim left As String = TestPrivateText(enc.GetString(bytes, skip, bytes.Length - skip), json)
                    If left <> "" Then Throw New Exception("it still holds " & left)
                End If
                ' Native Solid Edge documents always carry the Windows user and computer names in their own streams (Last
                ' Author, version history, the Parasolid header); the builder cannot remove those, central redaction does
                ' before anything is published. They are scanned for user folders. Every other file, of any extension, is
                ' scanned for the names too.
                Dim hit As String
                If ext = ".par" OrElse ext = ".psm" OrElse ext = ".asm" OrElse ext = ".dft" OrElse ext = ".pwd" Then
                    hit = SolidEdgeFixtureBuilder.PrivateInBytes(bytes, "")
                Else
                    hit = SolidEdgeFixtureBuilder.PrivateInBytes(bytes, BytesNamePattern())
                End If
                If hit <> "" Then Throw New Exception("it holds " & hit)
            Catch ex As Exception
                RemovePrivateFile(full)
                Notes.Add("privacy: removed " & HidePrivatePath(Relative(run, full), False) & ": " & HidePrivatePath(ex.Message, False))
            End Try
        Next
        For Each full As String In sheetZips
            Try
                Dim sheets As String() = Directory.GetFiles(SheetFolderOf(full))
                Array.Sort(sheets, StringComparer.OrdinalIgnoreCase)
                For Each sheet As String In sheets
                    If Dropped.ContainsKey(sheet) Then Throw New Exception("the sweep removed " & Path.GetFileName(sheet))
                Next
                System.IO.File.Delete(full)
                Using archive As System.IO.Compression.ZipArchive = System.IO.Compression.ZipFile.Open(full, System.IO.Compression.ZipArchiveMode.Create)
                    For Each sheet As String In sheets
                        System.IO.Compression.ZipFileExtensions.CreateEntryFromFile(archive, sheet, Path.GetFileName(sheet), System.IO.Compression.CompressionLevel.Optimal)
                    Next
                End Using
            Catch ex As Exception
                RemovePrivateFile(full)
                Notes.Add("privacy: removed " & HidePrivatePath(Relative(run, full), False) & ": " & HidePrivatePath(ex.Message, False))
            End Try
        Next
    End Sub
    ' A recipe whose file the sweep removed fails in results.json: by its file list, or, for a file no recipe lists, by the
    ' recipe that was running when the file was written. Nothing claims a file the zip does not hold.
    Public Sub UpdatePrivacyResults(ByVal run As String)
        If Dropped.Count = 0 Then Return
        Dim resultsPath As String = Path.Combine(run, "results.json")
        If Not System.IO.File.Exists(resultsPath) OrElse Dropped.ContainsKey(resultsPath) Then Return
        Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
        Dim rows As Object() = CType(serializer.DeserializeObject(System.IO.File.ReadAllText(resultsPath)), Object())
        Dim owned As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        For Each item As Object In rows
            Dim row As Dictionary(Of String, Object) = CType(item, Dictionary(Of String, Object))
            Dim lost As New List(Of String)()
            If row.ContainsKey("files") AndAlso row("files") IsNot Nothing Then
                For Each f As Object In CType(row("files"), Object())
                    Dim full As String = Path.Combine(run, CStr(f))
                    If Dropped.ContainsKey(full) Then
                        lost.Add(CStr(f))
                        owned.Add(full)
                    End If
                Next
            End If
            Dim started As DateTime = DateTime.MinValue
            If row.ContainsKey("started_utc") Then started = DateTime.Parse(CStr(row("started_utc")), Nothing, Globalization.DateTimeStyles.RoundtripKind).ToUniversalTime()
            Dim seconds As Double = 0
            If row.ContainsKey("seconds") Then seconds = Convert.ToDouble(row("seconds"), Globalization.CultureInfo.InvariantCulture)
            Dim ended As DateTime = started.AddSeconds(seconds + 2)
            For Each pair As KeyValuePair(Of String, DateTime) In Dropped
                Dim rel As String = Relative(run, pair.Key)
                If started <> DateTime.MinValue AndAlso pair.Value >= started.AddSeconds(-2) AndAlso pair.Value <= ended AndAlso Not lost.Contains(rel) Then
                    lost.Add(rel)
                    owned.Add(pair.Key)
                End If
            Next
            If lost.Count > 0 Then
                Dim shown As New List(Of String)()
                For Each f As String In lost
                    shown.Add(HidePrivatePath(f, False))
                Next
                row("status") = "failed"
                row("error") = CStr(row("id")) & ": privacy: " & String.Join(", ", shown.ToArray()) & " removed before zipping: it held something private or could not be checked"
                row("files") = New Object() {}
            End If
        Next
        System.IO.File.WriteAllText(resultsPath, serializer.Serialize(rows))
        For Each key As String In Dropped.Keys
            If Not owned.Contains(key) AndAlso Not String.Equals(key, resultsPath, StringComparison.OrdinalIgnoreCase) Then Notes.Add("privacy: " & HidePrivatePath(Relative(run, key), False) & " belonged to no recipe")
        Next
    End Sub
    ' The zip, entry by entry, under the run folder's name with forward slashes (Windows PowerShell 5.1's whole-folder call
    ' writes backslash names, which the zip format forbids). Files the sweep removed are left out.
    Public Function WriteZip(ByVal run As String) As String
        Dim zip As String = run & ".zip"
        Dim top As String = Path.GetFileName(run.TrimEnd("\"c))
        Using archive As System.IO.Compression.ZipArchive = System.IO.Compression.ZipFile.Open(zip, System.IO.Compression.ZipArchiveMode.Create)
            Dim files As String() = Directory.GetFiles(run, "*", SearchOption.AllDirectories)
            Array.Sort(files, StringComparer.OrdinalIgnoreCase)
            For Each full As String In files
                If Dropped.ContainsKey(full) Then Continue For
                If String.Equals(Path.GetExtension(full), ".log", StringComparison.OrdinalIgnoreCase) Then
                    ' Check the exact bytes archived, including run/progress and STEP translation logs.
                    ' The sweep redacts first; a read/scan failure here aborts hand-over.
                    Dim bytes As Byte() = System.IO.File.ReadAllBytes(full)
                    Dim hit As String = SolidEdgeFixtureBuilder.PrivateInBytes(bytes, BytesNamePattern())
                    If hit <> "" Then Throw New Exception("A log failed the final privacy check; no result zip can be shared.")
                    Dim entry As System.IO.Compression.ZipArchiveEntry = archive.CreateEntry(top & "/" & Relative(run, full).Replace("\", "/"), System.IO.Compression.CompressionLevel.Optimal)
                    Using output As Stream = entry.Open()
                        output.Write(bytes, 0, bytes.Length)
                    End Using
                Else
                System.IO.Compression.ZipFileExtensions.CreateEntryFromFile(archive, full, top & "/" & Relative(run, full).Replace("\", "/"), System.IO.Compression.CompressionLevel.Optimal)
                End If
            Next
        End Using
        Return zip
    End Function
    ' The first free name for a copy: name.zip, name-2.zip, ... Never overwrites.
    Private Function FreeCopy(ByVal folder As String, ByVal leaf As String) As String
        Dim stem As String = Path.GetFileNameWithoutExtension(leaf)
        Dim copy As String = Path.Combine(folder, leaf)
        Dim n As Integer = 2
        While System.IO.File.Exists(copy)
            copy = Path.Combine(folder, stem & "-" & CStr(n) & Path.GetExtension(leaf))
            n += 1
        End While
        Return copy
    End Function
    ' The Desktop as Windows resolves it (a redirected or OneDrive Desktop too); never built from the profile path.
    Public Function DesktopFolder() As String
        Dim d As String = ""
        Try
            d = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
        Catch
        End Try
        If d = "" OrElse Not Directory.Exists(d) Then
            Try
                Dim shell As Object = CreateObject("Shell.Application")
                d = CStr(shell.Namespace(16).Self.Path)
            Catch
                d = ""
            End Try
        End If
        If d <> "" AndAlso Directory.Exists(d) Then Return d
        Return ""
    End Function

    ' ---- the run ----
    Public Const RecipeBudgetSeconds As Integer = 120
    ' About this many recipes per part (--part-size / -PartSize); a family of variants is never split.
    Public PartSize As Integer = 20
    ' One line per outcome, what the console prints or the Done box shows.
    Public Lines As New List(Of String)()
    Public ZipPath As String = ""
    Public HandedOver As String = ""
    Public Function Unattended() As Boolean
        Return Environment.GetEnvironmentVariable("FIXTURE_UNATTENDED") = "1" OrElse Not Environment.UserInteractive
    End Function
    Public Function DesignCount(ByVal payload As String) As Integer
        Return PayloadDesigns(payload).Length
    End Function
    ' The recipe family: P05 for P05a..P05f. A variant is checked against its base in the same run (differs_from).
    Public Function RecipeFamily(ByVal id As String) As String
        Return System.Text.RegularExpressions.Regex.Match(id, "^[A-Z]+[0-9]+").Value
    End Function
    ' The parts, in the builder's order: a new part starts once the current one holds PartSize recipes and the family
    ' changes, so a variant always lands in the same part as its base.
    Public Function PartGroups(ByVal all As Object()) As List(Of List(Of Object))
        Dim groups As New List(Of List(Of Object))()
        Dim current As New List(Of Object)()
        Dim last As String = Nothing
        For Each design As Object In all
            Dim family As String = RecipeFamily(CStr(CType(design, Dictionary(Of String, Object))("id")))
            If current.Count >= Math.Max(1, PartSize) AndAlso family <> last Then
                groups.Add(current)
                current = New List(Of Object)()
            End If
            current.Add(design)
            last = family
        Next
        If current.Count > 0 Then groups.Add(current)
        Return groups
    End Function
    Private Function PayloadDesigns(ByVal payload As String) As Object()
        Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
        Return CType(serializer.DeserializeObject(payload), Object())
    End Function
    Public Function PartCount(ByVal payload As String) As Integer
        Return PartGroups(PayloadDesigns(payload)).Count
    End Function
    ' Part k of n (PartGroups); part 0 is the whole run.
    Public Function PartPayload(ByVal payload As String, ByVal part As Integer) As String
        If part <= 0 Then Return payload
        Dim groups As List(Of List(Of Object)) = PartGroups(PayloadDesigns(payload))
        If part > groups.Count Then Throw New Exception("there is no part " & CStr(part) & ": the run has " & CStr(groups.Count) & " parts")
        Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
        Return serializer.Serialize(groups(part - 1).ToArray())
    End Function
    ' The part a run builds next, remembered per builder version in C:\Users\Public\FixtureOut (names no one).
    Private Function NextPartFile() As String
        Return Path.Combine(PublicRoot(), ".next-part-" & SolidEdgeFixtureBuilder.BuilderVersion & ".txt")
    End Function
    Public Function RememberedNextPart(ByVal parts As Integer) As Integer
        Try
            Dim n As Integer = CInt(System.IO.File.ReadAllText(NextPartFile()).Trim())
            If n >= 1 AndAlso n <= parts Then Return n
        Catch
        End Try
        Return 1
    End Function
    Public Sub RememberFinishedPart(ByVal part As Integer, ByVal parts As Integer)
        If part <= 0 Then Return
        Try
            Directory.CreateDirectory(PublicRoot())
            System.IO.File.WriteAllText(NextPartFile(), CStr(If(part < parts, part + 1, 1)))
        Catch
        End Try
    End Sub
    ' The whole run: build folder, preflight, recipes, sweep, zip, hand-over. Throws with a message meant for the person.
    Public Sub Launch(ByVal outputFolder As String, ByVal payload As String, ByVal part As Integer)
        Lines.Clear() : Notes.Clear() : Dropped.Clear() : ZipPath = "" : HandedOver = ""
        Dim root As String = PublicRoot()
        Dim chosen As String = If(String.IsNullOrEmpty(outputFolder), root, Path.GetFullPath(outputFolder))
        ' Build straight in the chosen folder only when it is under C:\Users\Public and names no one; otherwise build in
        ' C:\Users\Public\FixtureOut and copy the finished zip to the chosen folder. The files then record only that folder.
        Dim buildParent As String = If(BuildFolderProblem(chosen) = "", chosen, root)
        Dim parts As Integer = PartCount(payload)
        Dim selected As String = PartPayload(payload, part)
        SolidEdgeFixtureBuilder.PartLabel = If(part > 0, CStr(part) & "/" & CStr(parts), "")
        Dim crash As Exception = Nothing
        Try
            SolidEdgeFixtureBuilder.Run(buildParent, selected)
        Catch ex As Exception
            crash = ex
        End Try
        Dim run As String = SolidEdgeFixtureBuilder.RunFolder
        ' The sweep runs after a crash too: nobody zipping the folder by hand gets private files.
        If run IsNot Nothing AndAlso Directory.Exists(run) Then
            PrivacySweep(run)
            UpdatePrivacyResults(run)
        End If
        If crash IsNot Nothing AndAlso (String.IsNullOrEmpty(run) OrElse Not File.Exists(Path.Combine(run, "results.json"))) Then Throw New Exception(HidePrivatePath(SolidEdgeFixtureBuilder.PersonMessage(crash), False), crash)
        Dim zip As String = WriteZip(run)
        If Not String.Equals(buildParent, chosen, StringComparison.OrdinalIgnoreCase) Then
            Directory.CreateDirectory(chosen)
            Dim copy As String = FreeCopy(chosen, Path.GetFileName(zip))
            System.IO.File.Copy(zip, copy)
            Lines.Add("Built in " & run & ", a neutral folder, so no folder of yours is recorded in the files.")
            zip = copy
        End If
        ' The finished, checked zip goes on the Desktop for a person (the build stays in the neutral folder). An unattended
        ' run (FIXTURE_UNATTENDED=1, a scheduled task) leaves the Desktop alone.
        HandedOver = zip
        If Not Unattended() Then
            Dim desk As String = DesktopFolder()
            If desk <> "" Then
                Try
                    Dim onDesk As String = FreeCopy(desk, Path.GetFileName(zip))
                    System.IO.File.Copy(zip, onDesk)
                    HandedOver = onDesk
                Catch ex As Exception
                    Lines.Add("The Desktop could not be written (" & HidePrivatePath(ex.Message, False) & "); the zip stays in " & Path.GetDirectoryName(zip) & ".")
                End Try
            End If
        End If
        ZipPath = zip
        Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
        Dim rows As Object() = New Object() {}
        Try
            rows = CType(serializer.DeserializeObject(System.IO.File.ReadAllText(Path.Combine(run, "results.json"))), Object())
        Catch
        End Try
        If rows.Length > 0 Then
            Dim firstRow As Dictionary(Of String, Object) = CType(rows(0), Dictionary(Of String, Object))
            If firstRow.ContainsKey("limits") Then Lines.Add(CStr(firstRow("limits")))
        End If
        Dim built As Integer = 0, notScripted As Integer = 0
        For Each item As Object In rows
            Dim status As String = CStr(CType(item, Dictionary(Of String, Object))("status"))
            If status = "ok" Then built += 1
            If status = "not_scripted" Then notScripted += 1
        Next
        For Each note As String In Notes
            Lines.Add(note)
        Next
        Lines.Add("Output folder: " & HidePrivatePath(run, False))
        Lines.Add(CStr(rows.Length) & " recipe" & If(rows.Length = 1, "", "s") & If(part > 0, " in part " & CStr(part) & " of " & CStr(parts), "") & ": " & CStr(built) & " built, " & CStr(rows.Length - built - notScripted) & " failed, " & CStr(notScripted) & " not scripted (details in FixtureBuilder.log).")
        If crash IsNot Nothing Then
            Dim retryPart As Integer = part
            If retryPart <= 0 Then
                Dim groups As List(Of List(Of Object)) = PartGroups(PayloadDesigns(payload))
                Dim lastId As String = CStr(CType(rows(rows.Length - 1), Dictionary(Of String, Object))("id"))
                For k As Integer = 0 To groups.Count - 1
                    For Each design As Object In groups(k)
                        If CStr(design("id")) = lastId Then retryPart = k + 1
                    Next
                Next
            End If
            ' Remember this part, rather than advancing past unfinished work.
            If retryPart = 1 Then
                RememberFinishedPart(parts, parts)
            Else
                RememberFinishedPart(retryPart - 1, parts)
            End If
            Throw New Exception("The builder stopped: " & HidePrivatePath(SolidEdgeFixtureBuilder.PersonMessage(crash), False) & vbCrLf & "Finished recipes are saved. Attach this file in the DM:" & vbCrLf & HandedOver & vbCrLf & "Restart Solid Edge and run part " & CStr(retryPart) & " of " & CStr(parts) & " again.", crash)
        End If
        If part > 0 AndAlso part < parts Then Lines.Add("Then run part " & CStr(part + 1) & " of " & CStr(parts) & ".")
    End Sub
    ' Select the zip in Explorer (a person only).
    Public Sub ShowZip()
        If Unattended() OrElse HandedOver = "" Then Return
        Try
            System.Diagnostics.Process.Start("explorer.exe", "/select,""" & HandedOver & """")
        Catch
        End Try
    End Sub
End Module
