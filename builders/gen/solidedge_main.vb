' The program Solid Edge starts: FixtureBuilder-SolidEdge.exe, picked in Solid Edge with Tools > Macros > Run Macro (its
' file filter is *.exe;*.dll, measured in Solid Edge 2026's umacro.dll). No PowerShell, no terminal, no admin rights: it
' attaches to the Solid Edge that started it, asks whole run or one part, builds, and ends with a box naming the zip on
' the Desktop. Arguments, for an operator's unattended run: --output <folder> --part <k> --unattended
Public Module FixtureBuilderProgram
    Private Const Title As String = "Solid Edge Fixture Builder"
    Private Function NextPartFile() As String
        Return Path.Combine(SolidEdgeFixtureHost.PublicRoot(), ".next-part-" & SolidEdgeFixtureBuilder.BuilderVersion & ".txt")
    End Function
    Private Function RememberedNextPart(ByVal parts As Integer) As Integer
        Try
            Dim n As Integer = CInt(File.ReadAllText(NextPartFile()).Trim())
            If n >= 1 AndAlso n <= parts Then Return n
        Catch
        End Try
        Return 1
    End Function
    Private Function Box(ByVal text As String, ByVal style As MsgBoxStyle) As MsgBoxResult
        Return MsgBox(text, style Or MsgBoxStyle.MsgBoxSetForeground Or MsgBoxStyle.SystemModal, Title & " " & SolidEdgeFixtureBuilder.BuilderVersion)
    End Function
    ' The file picker for a missing template (template step c): only when a person is there.
    Private Function PickTemplate(ByVal kind As String, ByVal suffix As String) As String
        Box("Solid Edge has no " & kind & " template the builder can use. Pick one " & kind & " template (" & suffix & ") in the next window, or Cancel to stop.", MsgBoxStyle.Information)
        Using dialog As New System.Windows.Forms.OpenFileDialog()
            dialog.Title = "Pick a Solid Edge " & kind & " template (" & suffix & ")"
            dialog.Filter = "Solid Edge " & kind & " (*" & suffix & ")|*" & suffix
            dialog.CheckFileExists = True
            If dialog.ShowDialog() = System.Windows.Forms.DialogResult.OK Then Return dialog.FileName
        End Using
        Return ""
    End Function
    <STAThread()>
    Public Function Main(ByVal args As String()) As Integer
        Dim output As String = ""
        Dim part As Integer = -1
        For i As Integer = 0 To args.Length - 1
            Select Case args(i).ToLowerInvariant()
                Case "--output" : If i + 1 < args.Length Then output = args(i + 1) : i += 1
                Case "--part" : If i + 1 < args.Length Then part = CInt(args(i + 1)) : i += 1
                Case "--unattended" : Environment.SetEnvironmentVariable("FIXTURE_UNATTENDED", "1")
            End Select
        Next
        Dim person As Boolean = Not SolidEdgeFixtureHost.Unattended()
        Dim payload As String = DesignsPayload()
        Dim parts As Integer = SolidEdgeFixtureHost.PartCount(payload)
        Dim count As Integer = SolidEdgeFixtureHost.DesignCount(payload)
        Try
            If person AndAlso part < 0 Then
                Dim nextPart As Integer = RememberedNextPart(parts)
                Dim answer As MsgBoxResult = Box(CStr(count) & " recipes. Before you start: save and close your own Solid Edge documents." & vbCrLf & vbCrLf & _
                    "Yes: build all of them now (about 15 minutes on a fast PC, longer on a virtual machine)." & vbCrLf & _
                    "No: build in " & CStr(parts) & " short parts of " & CStr(SolidEdgeFixtureHost.PartSize) & " recipes (about 5 minutes each). Part " & CStr(nextPart) & " is next." & vbCrLf & _
                    "Cancel: stop now.", MsgBoxStyle.YesNoCancel Or MsgBoxStyle.Question)
                If answer = MsgBoxResult.Cancel Then Return 2
                If answer = MsgBoxResult.Yes Then
                    part = 0
                Else
                    Dim typed As String = InputBox("Which part, 1 to " & CStr(parts) & "?", Title, CStr(nextPart))
                    If typed.Trim() = "" Then Return 2
                    Dim k As Integer
                    If Not Integer.TryParse(typed.Trim(), k) OrElse k < 1 OrElse k > parts Then
                        Box("There is no part " & typed.Trim() & ": type a number from 1 to " & CStr(parts) & ". Run the builder again.", MsgBoxStyle.Exclamation)
                        Return 2
                    End If
                    part = k
                End If
            End If
            If part < 0 Then part = 0
            If part > parts Then Throw New Exception("--part takes 1 to " & CStr(parts) & ", or 0 for the whole run")
            If person Then SolidEdgeFixtureBuilder.TemplatePicker = AddressOf PickTemplate
            SolidEdgeFixtureHost.Launch(output, payload, part)
            If part > 0 Then
                Try
                    Directory.CreateDirectory(SolidEdgeFixtureHost.PublicRoot())
                    File.WriteAllText(NextPartFile(), CStr(If(part < parts, part + 1, 1)))
                Catch
                End Try
            End If
        Catch ex As Exception
            ' Launch's own message is already the person's (the preflight's words, or "The builder stopped: ..."), names hidden.
            Dim text As String = SolidEdgeFixtureHost.HidePrivatePath(ex.Message, False)
            For Each note As String In SolidEdgeFixtureHost.Notes
                text &= vbCrLf & note
            Next
            If person Then
                Box(text & vbCrLf & vbCrLf & "If this does not tell you what to do, send a screenshot of this box to Dutchy in your Discord direct message.", MsgBoxStyle.Critical)
            Else
                Console.Error.WriteLine(text)
            End If
            Return 1
        End Try
        Dim summary As String = String.Join(vbCrLf, SolidEdgeFixtureHost.Lines.ToArray())
        If person Then
            SolidEdgeFixtureHost.ShowZip()
            ' The one real path a person sees: the zip on their own Desktop, in their own box.
            Box(summary & vbCrLf & vbCrLf & "Attach this file in the DM:" & vbCrLf & SolidEdgeFixtureHost.HandedOver, MsgBoxStyle.Information)
        Else
            Console.WriteLine(summary)
            Console.WriteLine(SolidEdgeFixtureHost.HidePrivatePath(SolidEdgeFixtureHost.HandedOver, False))
        End If
        Return 0
    End Function
__PAYLOAD__
End Module
