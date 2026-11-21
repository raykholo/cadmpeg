# Requires Windows PowerShell 5.1 (64 bit), .NET Framework 4.x, running Solid Edge.
param([string]$OutputFolder = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'FixtureBuilder'))
$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -eq 'Core') { throw 'Use Windows PowerShell 5.1, not PowerShell Core.' }
if ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { throw 'Start powershell.exe -STA.' }
$source = @'
Option Explicit On
Option Strict Off
Imports System
Imports System.IO
Imports Microsoft.VisualBasic
Imports System.Collections.Generic
Imports System.Web.Script.Serialization

Public Module SolidEdgeFixtureBuilder
    Public RunFolder As String
    Private stepName As String
    <System.Runtime.InteropServices.DllImport("oleaut32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, PreserveSig:=False)>
    Private Sub LoadTypeLibEx(ByVal filename As String, ByVal kind As Integer, ByRef library As System.Runtime.InteropServices.ComTypes.ITypeLib)
    End Sub
    Private programFolder As String
    Private apiTypes As New Dictionary(Of String, Type)()
    Private Sub ImportLibrary(ByVal filename As String)
        Try
19: Dim library As System.Runtime.InteropServices.ComTypes.ITypeLib = Nothing
20: LoadTypeLibEx(filename, 2, library)
21: Dim assembly As System.Reflection.Assembly = InteropSink.ConvertLibrary(library)
        For Each loaded As System.Reflection.Assembly In InteropSink.Cache.Values
            For Each item As Type In loaded.GetTypes()
24: If Not apiTypes.ContainsKey(item.Name) Then apiTypes.Add(item.Name, item)
            Next
        Next
        Catch ex As Exception
28: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub InitializeInterop(ByVal app As Object)
        Try
34: If programFolder IsNot Nothing Then Return
35: Dim processId As Integer = CInt(app.ProcessID)
36: If processId = 0 Then Throw New Exception("Cannot find running Solid Edge process")
37: Dim folder As String = Path.GetDirectoryName(System.Diagnostics.Process.GetProcessById(processId).MainModule.FileName)
38: ImportLibrary(Path.Combine(folder, "Part.tlb"))
39: ImportLibrary(Path.Combine(folder, "constant.tlb"))
        programFolder = folder
        Catch ex As Exception
42: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function ApiType(ByVal name As String) As Type
        Try
48: If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        ' Additional Solid Edge libraries are discovered under this running install.
        For Each filename As String In Directory.GetFiles(programFolder, "*.tlb")
51: ImportLibrary(filename)
52: If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        Next
54: Throw New Exception("Installed type libraries have no type " & name)
        Catch ex As Exception
56: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function ApiConstant(ByVal group As String, ByVal name As String) As Object
        Try
62: Return [Enum].Parse(ApiType(group), name, False)
        Catch ex As Exception
64: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function TypedArray(ByVal name As String, ByVal items As Object()) As Array
        Try
70: Dim element As Type
        Select Case name
            Case "Double" : element = GetType(Double)
            Case "Int32" : element = GetType(Integer)
            Case "Object" : element = GetType(Object)
            Case Else : element = ApiType(name)
        End Select
77: If element IsNot GetType(Object) AndAlso Not element.IsInterface AndAlso Not element.IsPrimitive AndAlso Not element.IsEnum Then Throw New Exception("Expected an interface, numeric or Object array: " & name)
78: Dim result As Array = Array.CreateInstance(element, items.Length)
        For i As Integer = 0 To items.Length - 1
80: result.SetValue(If(element Is GetType(Integer), CType(Convert.ToInt32(items(i)), Object), items(i)), i)
        Next
82: Return result
        Catch ex As Exception
84: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub LogMessage(ByVal message As String)
        Console.WriteLine(message)
        File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), message & Environment.NewLine)
    End Sub
    Private Function DispatchError(ByVal ex As Exception) As Boolean
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
96: Return ex.HResult = -2147352571 OrElse ex.HResult = -2147024809
    End Function
    Private Sub LogDispatchFailure(ByVal ex As Exception, ByVal operation As String)
99: If Not DispatchError(ex) Then Return
        Try
101: Dim parts As String() = operation.Split("."c)
102: Dim owner As Type = ApiType(parts(parts.Length - 2))
            For Each method As System.Reflection.MethodInfo In owner.GetMethods()
104: If method.Name <> parts(parts.Length - 1) Then Continue For
105: Dim parameters As New List(Of String)()
                For Each parameter As System.Reflection.ParameterInfo In method.GetParameters()
                    parameters.Add(parameter.Name & ":" & parameter.ParameterType.ToString() & If(parameter.IsOptional, " optional", ""))
                Next
                LogMessage(operation & " installed signature: (" & String.Join(", ", parameters.ToArray()) & ")")
            Next
        Catch diagnostic As Exception
            LogMessage(operation & " signature diagnostic failed: " & SafeError(diagnostic))
        End Try
    End Sub
    Private Function ArrayShape(ByVal source As Array, ByVal kind As Integer, ByVal values As Boolean) As Array
116: Dim items(source.Length - 1) As Object
        source.CopyTo(items, 0)
118: If values AndAlso kind = 2 Then
            For i As Integer = 0 To items.Length - 1
                items(i) = [Enum].ToObject(ApiType("FeaturePropertyConstants"), Convert.ToInt32(items(i)))
            Next
        End If
123: Return TypedArray(If(values, If(kind = 0, "Int32", If(kind = 1, "Object", "FeaturePropertyConstants")), If(kind = 0, "Profile", "Object")), items)
    End Function
    Private Function InvokeModels(ByVal models As Object, ByVal member As String, ByVal args As Object()) As Object
        ' Invoke the imported signature directly so Object parameters retain their VARIANT shape.
127: Dim method As System.Reflection.MethodInfo = ApiType("Models").GetMethod(member)
128: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
129: Dim actual(parameters.Length - 1) As Object
        For i As Integer = 0 To actual.Length - 1
            actual(i) = If(i < args.Length, args(Math.Min(i, args.Length - 1)), System.Reflection.Missing.Value)
        Next
133: Return method.Invoke(models, actual)
    End Function
    Private Function TrySectionShapes(ByVal models As Object, ByVal member As String, ByVal original As Object()) As Object
136: Dim section As Integer = If(member = "AddSweptProtrusion", 4, 1)
137: Dim origin As Integer = section + 2
138: Dim lastFailure As Exception = Nothing
139: Dim signatureLogged As Boolean = False
        LogMessage(member & " shapes: profiles 0=Profile[] 1=Object[]; types 0=Int32[] 1=Object[] of Int32 2=FeaturePropertyConstants[]; origins 0=Object[] of Double[2] 1=Double[n,2] 2=Nothing; maps 0=Nothing 1=empty Object[]")
        For profileKind As Integer = 0 To 1
        For typeKind As Integer = 0 To 2
        For originKind As Integer = 0 To 2
        For mapKind As Integer = 0 To 1
        For traceProfileKind As Integer = 0 To If(section = 4, 1, 0)
        For traceTypeKind As Integer = 0 To If(section = 4, 2, 0)
147: Dim args As Object() = DirectCast(original.Clone(), Object())
            args(section) = ArrayShape(DirectCast(original(section), Array), profileKind, False)
            args(section + 1) = ArrayShape(DirectCast(original(section + 1), Array), typeKind, True)
150: If section = 4 Then
                args(1) = ArrayShape(DirectCast(original(1), Array), traceProfileKind, False)
                args(2) = ArrayShape(DirectCast(original(2), Array), traceTypeKind, True)
            End If
154: If originKind = 1 Then
155: Dim pairs As Array = DirectCast(original(origin), Array)
156: Dim matrix(pairs.Length - 1, 1) As Double
                For i As Integer = 0 To pairs.Length - 1
158: Dim pair As Array = DirectCast(pairs.GetValue(i), Array)
                    matrix(i, 0) = CDbl(pair.GetValue(0))
                    matrix(i, 1) = CDbl(pair.GetValue(1))
                Next
                args(origin) = matrix
            ElseIf originKind = 2 Then
                args(origin) = Nothing
            End If
            args(origin + 1) = If(mapKind = 0, Nothing, New Object() {})
167: Dim shape As String = "profiles=" & profileKind & " types=" & typeKind & " origins=" & originKind & " maps=" & mapKind & " traceProfiles=" & traceProfileKind & " traceTypes=" & traceTypeKind
            Try
169: Dim result As Object = InvokeModels(models, member, args)
170: If result Is Nothing Then Throw New Exception(member & " returned Nothing")
                LogMessage(stepName & " accepted " & shape)
172: Return result
            Catch ex As Exception
174: If Not DispatchError(ex) Then Throw
175: If Not signatureLogged Then
                    LogDispatchFailure(ex, "Models." & member)
                    signatureLogged = True
                End If
                LogMessage(stepName & " rejected " & shape & ": " & SafeError(ex))
                lastFailure = ex
            End Try
        Next
        Next
        Next
        Next
        Next
        Next
188: Throw New Exception(member & " exhausted argument shapes", lastFailure)
    End Function
    Public Sub DiagnoseLoft(ByVal output As String)
191: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        Directory.CreateDirectory(output)
        RunFolder = output
194: Dim doc As Object = Nothing
195: Dim alerts As Boolean = CBool(app.DisplayAlerts)
        Try
            app.DisplayAlerts = False
198: doc = app.Documents.Add("SolidEdge.PartDocument")
199: doc.ModelingMode = 2
            InitializeInterop(app)
201: Dim first As Object = BasePlane(doc, "XY")
202: Dim second As Object = doc.RefPlanes.AddParallelByDistance(first, 0.02, ApiConstant("ReferenceElementConstants", "igNormalSide"))
203: Dim profiles As New List(Of Object)()
            For Each plane As Object In New Object() {first, second}
205: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
                profile.Circles2d.AddByCenterRadius(0.0, 0.0, 0.005)
207: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic circle validation failed")
                profiles.Add(profile)
            Next
210: stepName = "diagnose Models.AddLoftedProtrusion"
211: Dim none As Object = ApiConstant("FeaturePropertyConstants", "igNone")
212: Dim kinds As Array = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
213: Dim origins As Object() = {New Double() {0, 0}, New Double() {0, 0}}
214: Dim result As Object = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, TypedArray("Profile", profiles.ToArray()), kinds, origins, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), none, 0.0, Nothing, none, 0.0, Nothing, none, 0.0, none, 0.0})
            LogMessage("Diagnostic loft succeeded; volume=" & CStr(result.Body.Volume))
        Finally
            Try
218: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            Finally
                app.DisplayAlerts = alerts
            End Try
        End Try
    End Sub

    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
227: If side = 3 Then Return side
228: Dim normal(2) As Double
229: plane.GetNormal(normal)
230: If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
231: Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
233: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
239: Dim u, v As Double
240: profile.Convert3DCoordinate(x, y, z, u, v)
241: Return If(index = 0, u, v)
        Catch ex As Exception
243: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
250: Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
251: Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
253: Dim candidate As Object = doc.RefPlanes.Item(i)
254: Dim normal(2), root(2) As Double
255: candidate.GetNormal(normal)
256: candidate.GetRootPoint(root)
257: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
259: If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
260: Return matches(0)
        Catch ex As Exception
262: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
268: If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
269: Return matches(0)
        Catch ex As Exception
271: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
277: Dim matches As New List(Of Object)()
278: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
280: Dim face As Object = faces.Item(i)
281: Dim low(2), high(2) As Double
282: Dim points() As Double = {x, y, z}
283: face.GetRange(low, high)
284: Dim inside As Boolean = True
            For k As Integer = 0 To 2
286: If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
288: If inside Then
289: Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
291: Dim flags(0) As Integer
292: Dim onFace(0) As Boolean
293: face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
294: face.GetNormal(1, parameters, normal)
295: face.GetPointAtParam(1, parameters, evaluated)
296: face.GetParamOnFace(1, parameters, onFace)
297: Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
298: If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
301: Return Unique(matches, "face")
        Catch ex As Exception
303: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
309: Dim matches As New List(Of Object)()
310: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
312: Dim edge As Object = edges.Item(i)
313: Dim low(2), high(2) As Double
314: Dim point() As Double = {x, y, z}
315: edge.GetRange(low, high)
316: Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
318: If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
319: If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
321: If fits Then matches.Add(edge)
        Next
323: Return Unique(matches, "straight edge")
        Catch ex As Exception
325: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
331: Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
333: Dim p(2) As Double
334: vertex.GetPointData(p)
335: If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
337: Return Unique(matches, "vertex")
        Catch ex As Exception
339: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
344: Dim matches As New List(Of Object)()
345: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
347: Dim face As Object = faces.Item(i)
348: Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
350: If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
356: Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
362: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
363: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
364: Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
365: Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
366: If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
367: Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
369: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
375: Dim low(2), high(2) As Double
376: face.GetRange(low, high)
377: Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
379: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
385: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
386: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
387: If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
389: If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
391: Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
393: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private Function Dependency(ByVal id As String) As String
        Try
400: Dim filename As String = Path.Combine(RunFolder, id & ".par")
401: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
402: Return filename
        Catch ex As Exception
404: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
412: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
415: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
423: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
427: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
429: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
433: Dim sets As Object = doc.Properties
434: Dim summary As Object = doc.SummaryInfo
        summary.Author = ""
        summary.Company = ""
        summary.Manager = ""
        ' LastSavedBy is read-only through SummaryInfo; use the property sets.
        sets.Item("SummaryInformation").Item("Author").Value = ""
        sets.Item("SummaryInformation").Item("Last Author").Value = ""
        sets.Item("DocumentSummaryInformation").Item("Manager").Value = ""
        sets.Item("DocumentSummaryInformation").Item("Company").Value = ""
        ' Also scrub personal fields supplied by templates in ProjectInfo and
        ' ExtendedSummaryInformation, without inventing absent properties.
        For Each group As Object In sets
            For Each prop As Object In group
                ' Solid Edge 2026 lists unnamed placeholder entries (enumerated as Nothing) in
                ' ExtendedSummaryInformation; skip them, and never let one property stop the scrub.
449: If prop Is Nothing Then Continue For
                Try
451: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
452: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
                Catch ex As Exception
                    ' Read-only or unnamed entries are left as they are.
                End Try
            Next
        Next
    End Sub

    Public Sub Run(ByVal output As String, ByVal payload As String)
461: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
462: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
463: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
465: Dim rows As New List(Of Object)()
        Try
            app.DisplayAlerts = False
468: Dim version As String = CStr(app.Version)
469: Dim parts As String() = version.Split("."c)
470: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
471: Dim build As String = parts(2) & "." & parts(3)
472: Dim label As String = "SolidEdge-" & version & "-Build-" & build
            label = System.Text.RegularExpressions.Regex.Replace(label, "[^A-Za-z0-9_.-]", "-")
            RunFolder = Path.Combine(output, label)
475: If Directory.Exists(RunFolder) OrElse File.Exists(RunFolder & ".zip") Then Throw New Exception("Choose a fresh output folder")
            Directory.CreateDirectory(RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
478: Dim id As String = CStr(design("id"))
479: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
480: Dim nativeSuffix As String = CStr(design("suffix"))
481: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
482: Dim doc As Object = Nothing
                Try
484: If CBool(design("scripted")) Then
485: stepName = "Documents.Add"
486: doc = app.Documents.Add(CStr(design("progid")))
487: stepName = "ModelingMode"
488: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
489: stepName = "runtime interop"
                        InitializeInterop(app)
491: BuildDesign(doc, id)
492: stepName = "privacy/native"
493: BlankProperties(doc)
494: stepName = "SaveAs/native"
495: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
496: stepName = "privacy/STEP"
497: BlankProperties(doc)
498: stepName = "SaveAs/STEP"
499: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
501: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
502: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
510: Dim location As Integer = Erl()
511: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
512: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                    row("status") = "failed"
                    row("error") = errorText
                Finally
517: If doc IsNot Nothing Then
                        Try
519: stepName = "Close"
520: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
522: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
528: If CStr(row("status")) = "failed" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
534: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
                                File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                                row("error") = CStr(row("error")) & "; " & errorText
                            End Try
                        Next
                        row("files") = New String() {}
                    End If
                    row("seconds") = clock.Elapsed.TotalSeconds
                    rows.Add(row)
                    File.WriteAllText(Path.Combine(RunFolder, "results.json"), serializer.Serialize(rows))
                End Try
            Next
        Finally
            app.DisplayAlerts = oldAlerts
        End Try
    End Sub

    Private Sub BuildDesign(ByVal doc As Object, ByVal id As String)
552: Dim arc6, axis12, axisline11, chamfer13, chamfer14, chamfer15, circle14, circle15, circle4, circle5, componentmodel6, componentmodel9, dimension15, dimension16, dimension20, dimension21, dimension5, dimension6, dimension7, dimension8, dimension9, edge11, edge12, edge13, face10, face11, face12, face13, face14, face7, face8, feature11, feature13, feature17, feature18, feature23, feature7, feature8, filename1, filename4, flange12, ground3, ground6, hole15, hole18, hole19, holedata14, holedata17, holedata18, line16, line17, line18, line19, line4, line5, line6, line7, line8, mirror24, model, occurrence2, occurrence5, pattern17, pattern20, pattern21, plane1, plane11, plane12, plane13, plane16, plane19, plane2, plane20, plane25, plane9, point12, point15, point16, profile11, profile13, profile14, profile15, profile3, profile4, ps10, ps12, ps13, ps14, ps2, ps3, reference11, reference8, relation12, round13, round14, round15, thinwall12, validation10, validation13, validation16, validation17, validation22, validation6, validation7, vertex13, vertex14 As Object
553: Dim array1, array10, array11, array12, array13, array14, array15, array16, array17, array18, array19, array2, array20, array21, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array9 As Array
        Try
        Select Case id
            Case "P01a"
557: stepName = "helpers.BasePlane"
558: plane1 = BasePlane(doc, "XY")
559: stepName = "doc.ProfileSets.Add"
560: ps2 = doc.ProfileSets.Add()
561: stepName = "ps2.Profiles.Add"
562: profile3 = ps2.Profiles.Add(plane1)
563: stepName = "profile3.Lines2d.AddBy2Points"
564: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
565: stepName = "profile3.Lines2d.AddBy2Points"
566: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
567: stepName = "profile3.Lines2d.AddBy2Points"
568: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
569: stepName = "profile3.Lines2d.AddBy2Points"
570: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
571: stepName = "profile3.Relations2d.AddKeypoint"
572: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
573: stepName = "profile3.Relations2d.AddKeypoint"
574: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
575: stepName = "profile3.Relations2d.AddKeypoint"
576: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
577: stepName = "profile3.Relations2d.AddKeypoint"
578: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
579: stepName = "profile3.Relations2d.AddFix"
580: profile3.Relations2d.AddFix(line4)
581: stepName = "profile3.Relations2d.AddFix"
582: profile3.Relations2d.AddFix(line6)
583: stepName = "profile3.Dimensions.Constraint"
584: profile3.Dimensions.Constraint = False
585: stepName = "profile3.Dimensions.AddLength"
586: dimension8 = profile3.Dimensions.AddLength(line4)
587: stepName = "profile3.Dimensions.AddLength"
588: dimension9 = profile3.Dimensions.AddLength(line5)
589: stepName = "profile3.End"
590: validation10 = profile3.[End](8)
591: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
592: stepName = "profile3.Visible"
593: profile3.Visible = False
594: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
595: array1 = TypedArray("Profile", New Object() {profile3})
596: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
597: stepName = "model.ExtrudedProtrusions.Item"
598: feature11 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
600: stepName = "helpers.BasePlane"
601: plane1 = BasePlane(doc, "XY")
602: stepName = "doc.ProfileSets.Add"
603: ps2 = doc.ProfileSets.Add()
604: stepName = "ps2.Profiles.Add"
605: profile3 = ps2.Profiles.Add(plane1)
606: stepName = "profile3.Lines2d.AddBy2Points"
607: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
608: stepName = "profile3.Lines2d.AddBy2Points"
609: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
610: stepName = "profile3.Lines2d.AddBy2Points"
611: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
612: stepName = "profile3.Lines2d.AddBy2Points"
613: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
614: stepName = "profile3.Relations2d.AddKeypoint"
615: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
616: stepName = "profile3.Relations2d.AddKeypoint"
617: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
618: stepName = "profile3.Relations2d.AddKeypoint"
619: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
620: stepName = "profile3.Relations2d.AddKeypoint"
621: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
622: stepName = "profile3.Relations2d.AddFix"
623: profile3.Relations2d.AddFix(line4)
624: stepName = "profile3.Relations2d.AddFix"
625: profile3.Relations2d.AddFix(line6)
626: stepName = "profile3.Dimensions.Constraint"
627: profile3.Dimensions.Constraint = False
628: stepName = "profile3.Dimensions.AddLength"
629: dimension8 = profile3.Dimensions.AddLength(line4)
630: stepName = "profile3.Dimensions.AddLength"
631: dimension9 = profile3.Dimensions.AddLength(line5)
632: stepName = "profile3.End"
633: validation10 = profile3.[End](8)
634: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
635: stepName = "profile3.Visible"
636: profile3.Visible = False
637: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
638: array2 = TypedArray("Profile", New Object() {profile3})
639: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
640: stepName = "model.ExtrudedProtrusions.Item"
641: feature11 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
643: stepName = "helpers.BasePlane"
644: plane1 = BasePlane(doc, "XZ")
645: stepName = "doc.ProfileSets.Add"
646: ps2 = doc.ProfileSets.Add()
647: stepName = "ps2.Profiles.Add"
648: profile3 = ps2.Profiles.Add(plane1)
649: stepName = "profile3.Lines2d.AddBy2Points"
650: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
651: stepName = "profile3.Lines2d.AddBy2Points"
652: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
653: stepName = "profile3.Lines2d.AddBy2Points"
654: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
655: stepName = "profile3.Lines2d.AddBy2Points"
656: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
657: stepName = "profile3.Relations2d.AddKeypoint"
658: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
659: stepName = "profile3.Relations2d.AddKeypoint"
660: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
661: stepName = "profile3.Relations2d.AddKeypoint"
662: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
663: stepName = "profile3.Relations2d.AddKeypoint"
664: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
665: stepName = "profile3.Relations2d.AddFix"
666: profile3.Relations2d.AddFix(line4)
667: stepName = "profile3.Relations2d.AddFix"
668: profile3.Relations2d.AddFix(line6)
669: stepName = "profile3.Dimensions.Constraint"
670: profile3.Dimensions.Constraint = False
671: stepName = "profile3.Dimensions.AddLength"
672: dimension8 = profile3.Dimensions.AddLength(line4)
673: stepName = "profile3.Dimensions.AddLength"
674: dimension9 = profile3.Dimensions.AddLength(line5)
675: stepName = "profile3.End"
676: validation10 = profile3.[End](8)
677: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
678: stepName = "profile3.Visible"
679: profile3.Visible = False
680: stepName = "profile3.Lines2d.AddBy2Points"
681: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
682: stepName = "profile3.SetAxisOfRevolution"
683: axis12 = profile3.SetAxisOfRevolution(axisline11)
684: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
685: array3 = TypedArray("Profile", New Object() {profile3})
686: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
687: stepName = "model.RevolvedProtrusions.Item"
688: feature13 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
690: stepName = "helpers.BasePlane"
691: plane1 = BasePlane(doc, "XZ")
692: stepName = "doc.ProfileSets.Add"
693: ps2 = doc.ProfileSets.Add()
694: stepName = "ps2.Profiles.Add"
695: profile3 = ps2.Profiles.Add(plane1)
696: stepName = "profile3.Lines2d.AddBy2Points"
697: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
698: stepName = "profile3.Lines2d.AddBy2Points"
699: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
700: stepName = "profile3.Lines2d.AddBy2Points"
701: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
702: stepName = "profile3.Lines2d.AddBy2Points"
703: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
704: stepName = "profile3.Relations2d.AddKeypoint"
705: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
706: stepName = "profile3.Relations2d.AddKeypoint"
707: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
708: stepName = "profile3.Relations2d.AddKeypoint"
709: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
710: stepName = "profile3.Relations2d.AddKeypoint"
711: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
712: stepName = "profile3.Relations2d.AddFix"
713: profile3.Relations2d.AddFix(line4)
714: stepName = "profile3.Relations2d.AddFix"
715: profile3.Relations2d.AddFix(line6)
716: stepName = "profile3.Dimensions.Constraint"
717: profile3.Dimensions.Constraint = False
718: stepName = "profile3.Dimensions.AddLength"
719: dimension8 = profile3.Dimensions.AddLength(line4)
720: stepName = "profile3.Dimensions.AddLength"
721: dimension9 = profile3.Dimensions.AddLength(line5)
722: stepName = "profile3.End"
723: validation10 = profile3.[End](8)
724: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
725: stepName = "profile3.Visible"
726: profile3.Visible = False
727: stepName = "profile3.Lines2d.AddBy2Points"
728: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
729: stepName = "profile3.SetAxisOfRevolution"
730: axis12 = profile3.SetAxisOfRevolution(axisline11)
731: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
732: array4 = TypedArray("Profile", New Object() {profile3})
733: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
734: stepName = "model.RevolvedProtrusions.Item"
735: feature13 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
737: stepName = "helpers.BasePlane"
738: plane1 = BasePlane(doc, "XY")
739: stepName = "doc.ProfileSets.Add"
740: ps2 = doc.ProfileSets.Add()
741: stepName = "ps2.Profiles.Add"
742: profile3 = ps2.Profiles.Add(plane1)
743: stepName = "profile3.Lines2d.AddBy2Points"
744: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
745: stepName = "profile3.Lines2d.AddBy2Points"
746: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
747: stepName = "profile3.Lines2d.AddBy2Points"
748: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
749: stepName = "profile3.Lines2d.AddBy2Points"
750: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
751: stepName = "profile3.Relations2d.AddKeypoint"
752: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
753: stepName = "profile3.Relations2d.AddKeypoint"
754: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
755: stepName = "profile3.Relations2d.AddKeypoint"
756: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
757: stepName = "profile3.Relations2d.AddKeypoint"
758: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
759: stepName = "profile3.Relations2d.AddFix"
760: profile3.Relations2d.AddFix(line4)
761: stepName = "profile3.Relations2d.AddFix"
762: profile3.Relations2d.AddFix(line6)
763: stepName = "profile3.Dimensions.Constraint"
764: profile3.Dimensions.Constraint = False
765: stepName = "profile3.Dimensions.AddLength"
766: dimension8 = profile3.Dimensions.AddLength(line4)
767: stepName = "profile3.Dimensions.AddLength"
768: dimension9 = profile3.Dimensions.AddLength(line5)
769: stepName = "profile3.End"
770: validation10 = profile3.[End](8)
771: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
772: stepName = "profile3.Visible"
773: profile3.Visible = False
774: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
775: array5 = TypedArray("Profile", New Object() {profile3})
776: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
777: stepName = "model.ExtrudedProtrusions.Item"
778: feature11 = model.ExtrudedProtrusions.Item(1)
779: stepName = "helpers.FaceAt"
780: face12 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
781: stepName = "doc.RefPlanes.AddParallelByDistance"
782: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
783: stepName = "doc.ProfileSets.Add"
784: ps14 = doc.ProfileSets.Add()
785: stepName = "ps14.Profiles.Add"
786: profile15 = ps14.Profiles.Add(plane13)
787: stepName = "profile15.Holes2d.Add"
788: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.0, 0.0, 0.01, 0), Coordinate(profile15, 0.0, 0.0, 0.01, 1))
789: stepName = "profile15.End"
790: validation17 = profile15.[End](1)
791: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
792: stepName = "profile15.Visible"
793: profile15.Visible = False
794: stepName = "doc.HoleDataCollection.Add"
795: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
796: stepName = "model.Holes.AddThroughAll"
797: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
            Case "P03b"
799: stepName = "helpers.BasePlane"
800: plane1 = BasePlane(doc, "XY")
801: stepName = "doc.ProfileSets.Add"
802: ps2 = doc.ProfileSets.Add()
803: stepName = "ps2.Profiles.Add"
804: profile3 = ps2.Profiles.Add(plane1)
805: stepName = "profile3.Lines2d.AddBy2Points"
806: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
807: stepName = "profile3.Lines2d.AddBy2Points"
808: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
809: stepName = "profile3.Lines2d.AddBy2Points"
810: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
811: stepName = "profile3.Lines2d.AddBy2Points"
812: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
813: stepName = "profile3.Relations2d.AddKeypoint"
814: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
815: stepName = "profile3.Relations2d.AddKeypoint"
816: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
817: stepName = "profile3.Relations2d.AddKeypoint"
818: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
819: stepName = "profile3.Relations2d.AddKeypoint"
820: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
821: stepName = "profile3.Relations2d.AddFix"
822: profile3.Relations2d.AddFix(line4)
823: stepName = "profile3.Relations2d.AddFix"
824: profile3.Relations2d.AddFix(line6)
825: stepName = "profile3.Dimensions.Constraint"
826: profile3.Dimensions.Constraint = False
827: stepName = "profile3.Dimensions.AddLength"
828: dimension8 = profile3.Dimensions.AddLength(line4)
829: stepName = "profile3.Dimensions.AddLength"
830: dimension9 = profile3.Dimensions.AddLength(line5)
831: stepName = "profile3.End"
832: validation10 = profile3.[End](8)
833: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
834: stepName = "profile3.Visible"
835: profile3.Visible = False
836: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
837: array6 = TypedArray("Profile", New Object() {profile3})
838: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
839: stepName = "model.ExtrudedProtrusions.Item"
840: feature11 = model.ExtrudedProtrusions.Item(1)
841: stepName = "helpers.FaceAt"
842: face12 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
843: stepName = "doc.RefPlanes.AddParallelByDistance"
844: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
845: stepName = "doc.ProfileSets.Add"
846: ps14 = doc.ProfileSets.Add()
847: stepName = "ps14.Profiles.Add"
848: profile15 = ps14.Profiles.Add(plane13)
849: stepName = "profile15.Holes2d.Add"
850: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.0, 0.0, 0.01, 0), Coordinate(profile15, 0.0, 0.0, 0.01, 1))
851: stepName = "profile15.End"
852: validation17 = profile15.[End](1)
853: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
854: stepName = "profile15.Visible"
855: profile15.Visible = False
856: stepName = "doc.HoleDataCollection.Add"
857: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
858: stepName = "model.Holes.AddThroughAll"
859: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
            Case "P04a"
861: stepName = "helpers.BasePlane"
862: plane1 = BasePlane(doc, "XY")
863: stepName = "doc.ProfileSets.Add"
864: ps2 = doc.ProfileSets.Add()
865: stepName = "ps2.Profiles.Add"
866: profile3 = ps2.Profiles.Add(plane1)
867: stepName = "profile3.Lines2d.AddBy2Points"
868: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
869: stepName = "profile3.Lines2d.AddBy2Points"
870: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
871: stepName = "profile3.Lines2d.AddBy2Points"
872: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
873: stepName = "profile3.Lines2d.AddBy2Points"
874: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
875: stepName = "profile3.Relations2d.AddKeypoint"
876: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
877: stepName = "profile3.Relations2d.AddKeypoint"
878: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
879: stepName = "profile3.Relations2d.AddKeypoint"
880: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
881: stepName = "profile3.Relations2d.AddKeypoint"
882: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
883: stepName = "profile3.Relations2d.AddFix"
884: profile3.Relations2d.AddFix(line4)
885: stepName = "profile3.Relations2d.AddFix"
886: profile3.Relations2d.AddFix(line6)
887: stepName = "profile3.Dimensions.Constraint"
888: profile3.Dimensions.Constraint = False
889: stepName = "profile3.Dimensions.AddLength"
890: dimension8 = profile3.Dimensions.AddLength(line4)
891: stepName = "profile3.Dimensions.AddLength"
892: dimension9 = profile3.Dimensions.AddLength(line5)
893: stepName = "profile3.End"
894: validation10 = profile3.[End](8)
895: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
896: stepName = "profile3.Visible"
897: profile3.Visible = False
898: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
899: array7 = TypedArray("Profile", New Object() {profile3})
900: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
901: stepName = "model.ExtrudedProtrusions.Item"
902: feature11 = model.ExtrudedProtrusions.Item(1)
903: stepName = "helpers.EdgeAt"
904: edge12 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
905: stepName = "model.Rounds.Add"
906: array8 = TypedArray("Edge", New Object() {edge12})
907: array9 = TypedArray("Double", New Object() {0.002})
908: round13 = model.Rounds.Add(1, array8, array9)
            Case "P04b"
910: stepName = "helpers.BasePlane"
911: plane1 = BasePlane(doc, "XY")
912: stepName = "doc.ProfileSets.Add"
913: ps2 = doc.ProfileSets.Add()
914: stepName = "ps2.Profiles.Add"
915: profile3 = ps2.Profiles.Add(plane1)
916: stepName = "profile3.Lines2d.AddBy2Points"
917: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
918: stepName = "profile3.Lines2d.AddBy2Points"
919: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
920: stepName = "profile3.Lines2d.AddBy2Points"
921: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
922: stepName = "profile3.Lines2d.AddBy2Points"
923: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
924: stepName = "profile3.Relations2d.AddKeypoint"
925: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
926: stepName = "profile3.Relations2d.AddKeypoint"
927: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
928: stepName = "profile3.Relations2d.AddKeypoint"
929: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
930: stepName = "profile3.Relations2d.AddKeypoint"
931: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
932: stepName = "profile3.Relations2d.AddFix"
933: profile3.Relations2d.AddFix(line4)
934: stepName = "profile3.Relations2d.AddFix"
935: profile3.Relations2d.AddFix(line6)
936: stepName = "profile3.Dimensions.Constraint"
937: profile3.Dimensions.Constraint = False
938: stepName = "profile3.Dimensions.AddLength"
939: dimension8 = profile3.Dimensions.AddLength(line4)
940: stepName = "profile3.Dimensions.AddLength"
941: dimension9 = profile3.Dimensions.AddLength(line5)
942: stepName = "profile3.End"
943: validation10 = profile3.[End](8)
944: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
945: stepName = "profile3.Visible"
946: profile3.Visible = False
947: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
948: array10 = TypedArray("Profile", New Object() {profile3})
949: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
950: stepName = "model.ExtrudedProtrusions.Item"
951: feature11 = model.ExtrudedProtrusions.Item(1)
952: stepName = "helpers.EdgeAt"
953: edge12 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
954: stepName = "model.Rounds.Add"
955: array11 = TypedArray("Edge", New Object() {edge12})
956: array12 = TypedArray("Double", New Object() {0.003})
957: round13 = model.Rounds.Add(1, array11, array12)
            Case "P04c"
959: stepName = "helpers.BasePlane"
960: plane1 = BasePlane(doc, "XY")
961: stepName = "doc.ProfileSets.Add"
962: ps2 = doc.ProfileSets.Add()
963: stepName = "ps2.Profiles.Add"
964: profile3 = ps2.Profiles.Add(plane1)
965: stepName = "profile3.Lines2d.AddBy2Points"
966: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
967: stepName = "profile3.Lines2d.AddBy2Points"
968: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
969: stepName = "profile3.Lines2d.AddBy2Points"
970: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
971: stepName = "profile3.Lines2d.AddBy2Points"
972: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
973: stepName = "profile3.Relations2d.AddKeypoint"
974: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
975: stepName = "profile3.Relations2d.AddKeypoint"
976: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
977: stepName = "profile3.Relations2d.AddKeypoint"
978: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
979: stepName = "profile3.Relations2d.AddKeypoint"
980: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
981: stepName = "profile3.Relations2d.AddFix"
982: profile3.Relations2d.AddFix(line4)
983: stepName = "profile3.Relations2d.AddFix"
984: profile3.Relations2d.AddFix(line6)
985: stepName = "profile3.Dimensions.Constraint"
986: profile3.Dimensions.Constraint = False
987: stepName = "profile3.Dimensions.AddLength"
988: dimension8 = profile3.Dimensions.AddLength(line4)
989: stepName = "profile3.Dimensions.AddLength"
990: dimension9 = profile3.Dimensions.AddLength(line5)
991: stepName = "profile3.End"
992: validation10 = profile3.[End](8)
993: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
994: stepName = "profile3.Visible"
995: profile3.Visible = False
996: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
997: array13 = TypedArray("Profile", New Object() {profile3})
998: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
999: stepName = "model.ExtrudedProtrusions.Item"
1000: feature11 = model.ExtrudedProtrusions.Item(1)
1001: stepName = "helpers.EdgeAt"
1002: edge12 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1003: stepName = "helpers.EdgeAt"
1004: edge13 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
1005: stepName = "model.Rounds.Add"
1006: array14 = TypedArray("Edge", New Object() {edge12, edge13})
1007: array15 = TypedArray("Double", New Object() {0.002, 0.002})
1008: round14 = model.Rounds.Add(2, array14, array15)
            Case "P04d"
1010: stepName = "helpers.BasePlane"
1011: plane1 = BasePlane(doc, "XY")
1012: stepName = "doc.ProfileSets.Add"
1013: ps2 = doc.ProfileSets.Add()
1014: stepName = "ps2.Profiles.Add"
1015: profile3 = ps2.Profiles.Add(plane1)
1016: stepName = "profile3.Lines2d.AddBy2Points"
1017: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1018: stepName = "profile3.Lines2d.AddBy2Points"
1019: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1020: stepName = "profile3.Lines2d.AddBy2Points"
1021: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1022: stepName = "profile3.Lines2d.AddBy2Points"
1023: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1024: stepName = "profile3.Relations2d.AddKeypoint"
1025: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1026: stepName = "profile3.Relations2d.AddKeypoint"
1027: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1028: stepName = "profile3.Relations2d.AddKeypoint"
1029: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1030: stepName = "profile3.Relations2d.AddKeypoint"
1031: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1032: stepName = "profile3.Relations2d.AddFix"
1033: profile3.Relations2d.AddFix(line4)
1034: stepName = "profile3.Relations2d.AddFix"
1035: profile3.Relations2d.AddFix(line6)
1036: stepName = "profile3.Dimensions.Constraint"
1037: profile3.Dimensions.Constraint = False
1038: stepName = "profile3.Dimensions.AddLength"
1039: dimension8 = profile3.Dimensions.AddLength(line4)
1040: stepName = "profile3.Dimensions.AddLength"
1041: dimension9 = profile3.Dimensions.AddLength(line5)
1042: stepName = "profile3.End"
1043: validation10 = profile3.[End](8)
1044: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1045: stepName = "profile3.Visible"
1046: profile3.Visible = False
1047: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1048: array16 = TypedArray("Profile", New Object() {profile3})
1049: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
1050: stepName = "model.ExtrudedProtrusions.Item"
1051: feature11 = model.ExtrudedProtrusions.Item(1)
1052: stepName = "helpers.EdgeAt"
1053: edge12 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1054: stepName = "helpers.VertexAt"
1055: vertex13 = VertexAt(edge12, 0.01, 0.015, 0.0)
1056: stepName = "helpers.VertexAt"
1057: vertex14 = VertexAt(edge12, 0.01, 0.015, 0.01)
1058: stepName = "model.Rounds.AddVariable"
1059: array17 = TypedArray("Edge", New Object() {edge12})
1060: array18 = TypedArray("Vertex", New Object() {vertex13, vertex14})
1061: array19 = TypedArray("Double", New Object() {0.001, 0.003})
1062: round15 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
            Case "P04e"
1064: stepName = "helpers.BasePlane"
1065: plane1 = BasePlane(doc, "XY")
1066: stepName = "doc.ProfileSets.Add"
1067: ps2 = doc.ProfileSets.Add()
1068: stepName = "ps2.Profiles.Add"
1069: profile3 = ps2.Profiles.Add(plane1)
1070: stepName = "profile3.Lines2d.AddBy2Points"
1071: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1072: stepName = "profile3.Lines2d.AddBy2Points"
1073: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1074: stepName = "profile3.Lines2d.AddBy2Points"
1075: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1076: stepName = "profile3.Lines2d.AddBy2Points"
1077: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1078: stepName = "profile3.Relations2d.AddKeypoint"
1079: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1080: stepName = "profile3.Relations2d.AddKeypoint"
1081: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1082: stepName = "profile3.Relations2d.AddKeypoint"
1083: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1084: stepName = "profile3.Relations2d.AddKeypoint"
1085: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1086: stepName = "profile3.Relations2d.AddFix"
1087: profile3.Relations2d.AddFix(line4)
1088: stepName = "profile3.Relations2d.AddFix"
1089: profile3.Relations2d.AddFix(line6)
1090: stepName = "profile3.Dimensions.Constraint"
1091: profile3.Dimensions.Constraint = False
1092: stepName = "profile3.Dimensions.AddLength"
1093: dimension8 = profile3.Dimensions.AddLength(line4)
1094: stepName = "profile3.Dimensions.AddLength"
1095: dimension9 = profile3.Dimensions.AddLength(line5)
1096: stepName = "profile3.End"
1097: validation10 = profile3.[End](8)
1098: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1099: stepName = "profile3.Visible"
1100: profile3.Visible = False
1101: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1102: array20 = TypedArray("Profile", New Object() {profile3})
1103: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
1104: stepName = "model.ExtrudedProtrusions.Item"
1105: feature11 = model.ExtrudedProtrusions.Item(1)
1106: stepName = "helpers.EdgeAt"
1107: edge12 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1108: stepName = "helpers.VertexAt"
1109: vertex13 = VertexAt(edge12, 0.01, 0.015, 0.0)
1110: stepName = "helpers.VertexAt"
1111: vertex14 = VertexAt(edge12, 0.01, 0.015, 0.01)
1112: stepName = "model.Rounds.AddVariable"
1113: array21 = TypedArray("Edge", New Object() {edge12})
1114: array22 = TypedArray("Vertex", New Object() {vertex13, vertex14})
1115: array23 = TypedArray("Double", New Object() {0.003, 0.001})
1116: round15 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
            Case "P05a"
1118: stepName = "helpers.BasePlane"
1119: plane1 = BasePlane(doc, "XY")
1120: stepName = "doc.ProfileSets.Add"
1121: ps2 = doc.ProfileSets.Add()
1122: stepName = "ps2.Profiles.Add"
1123: profile3 = ps2.Profiles.Add(plane1)
1124: stepName = "profile3.Lines2d.AddBy2Points"
1125: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1126: stepName = "profile3.Lines2d.AddBy2Points"
1127: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1128: stepName = "profile3.Lines2d.AddBy2Points"
1129: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1130: stepName = "profile3.Lines2d.AddBy2Points"
1131: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1132: stepName = "profile3.Relations2d.AddKeypoint"
1133: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1134: stepName = "profile3.Relations2d.AddKeypoint"
1135: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1136: stepName = "profile3.Relations2d.AddKeypoint"
1137: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1138: stepName = "profile3.Relations2d.AddKeypoint"
1139: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1140: stepName = "profile3.Relations2d.AddFix"
1141: profile3.Relations2d.AddFix(line4)
1142: stepName = "profile3.Relations2d.AddFix"
1143: profile3.Relations2d.AddFix(line6)
1144: stepName = "profile3.Dimensions.Constraint"
1145: profile3.Dimensions.Constraint = False
1146: stepName = "profile3.Dimensions.AddLength"
1147: dimension8 = profile3.Dimensions.AddLength(line4)
1148: stepName = "profile3.Dimensions.AddLength"
1149: dimension9 = profile3.Dimensions.AddLength(line5)
1150: stepName = "profile3.End"
1151: validation10 = profile3.[End](8)
1152: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1153: stepName = "profile3.Visible"
1154: profile3.Visible = False
1155: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1156: array24 = TypedArray("Profile", New Object() {profile3})
1157: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
1158: stepName = "model.ExtrudedProtrusions.Item"
1159: feature11 = model.ExtrudedProtrusions.Item(1)
1160: stepName = "helpers.EdgeAt"
1161: edge12 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1162: stepName = "model.Chamfers.AddEqualSetback"
1163: array25 = TypedArray("Edge", New Object() {edge12})
1164: chamfer13 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
            Case "P05b"
1166: stepName = "helpers.BasePlane"
1167: plane1 = BasePlane(doc, "XY")
1168: stepName = "doc.ProfileSets.Add"
1169: ps2 = doc.ProfileSets.Add()
1170: stepName = "ps2.Profiles.Add"
1171: profile3 = ps2.Profiles.Add(plane1)
1172: stepName = "profile3.Lines2d.AddBy2Points"
1173: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1174: stepName = "profile3.Lines2d.AddBy2Points"
1175: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1176: stepName = "profile3.Lines2d.AddBy2Points"
1177: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1178: stepName = "profile3.Lines2d.AddBy2Points"
1179: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1180: stepName = "profile3.Relations2d.AddKeypoint"
1181: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1182: stepName = "profile3.Relations2d.AddKeypoint"
1183: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1184: stepName = "profile3.Relations2d.AddKeypoint"
1185: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1186: stepName = "profile3.Relations2d.AddKeypoint"
1187: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1188: stepName = "profile3.Relations2d.AddFix"
1189: profile3.Relations2d.AddFix(line4)
1190: stepName = "profile3.Relations2d.AddFix"
1191: profile3.Relations2d.AddFix(line6)
1192: stepName = "profile3.Dimensions.Constraint"
1193: profile3.Dimensions.Constraint = False
1194: stepName = "profile3.Dimensions.AddLength"
1195: dimension8 = profile3.Dimensions.AddLength(line4)
1196: stepName = "profile3.Dimensions.AddLength"
1197: dimension9 = profile3.Dimensions.AddLength(line5)
1198: stepName = "profile3.End"
1199: validation10 = profile3.[End](8)
1200: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1201: stepName = "profile3.Visible"
1202: profile3.Visible = False
1203: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1204: array26 = TypedArray("Profile", New Object() {profile3})
1205: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
1206: stepName = "model.ExtrudedProtrusions.Item"
1207: feature11 = model.ExtrudedProtrusions.Item(1)
1208: stepName = "helpers.EdgeAt"
1209: edge12 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1210: stepName = "model.Chamfers.AddEqualSetback"
1211: array27 = TypedArray("Edge", New Object() {edge12})
1212: chamfer13 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
            Case "P05c"
1214: stepName = "helpers.BasePlane"
1215: plane1 = BasePlane(doc, "XY")
1216: stepName = "doc.ProfileSets.Add"
1217: ps2 = doc.ProfileSets.Add()
1218: stepName = "ps2.Profiles.Add"
1219: profile3 = ps2.Profiles.Add(plane1)
1220: stepName = "profile3.Lines2d.AddBy2Points"
1221: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1222: stepName = "profile3.Lines2d.AddBy2Points"
1223: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1224: stepName = "profile3.Lines2d.AddBy2Points"
1225: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1226: stepName = "profile3.Lines2d.AddBy2Points"
1227: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1228: stepName = "profile3.Relations2d.AddKeypoint"
1229: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1230: stepName = "profile3.Relations2d.AddKeypoint"
1231: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1232: stepName = "profile3.Relations2d.AddKeypoint"
1233: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1234: stepName = "profile3.Relations2d.AddKeypoint"
1235: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1236: stepName = "profile3.Relations2d.AddFix"
1237: profile3.Relations2d.AddFix(line4)
1238: stepName = "profile3.Relations2d.AddFix"
1239: profile3.Relations2d.AddFix(line6)
1240: stepName = "profile3.Dimensions.Constraint"
1241: profile3.Dimensions.Constraint = False
1242: stepName = "profile3.Dimensions.AddLength"
1243: dimension8 = profile3.Dimensions.AddLength(line4)
1244: stepName = "profile3.Dimensions.AddLength"
1245: dimension9 = profile3.Dimensions.AddLength(line5)
1246: stepName = "profile3.End"
1247: validation10 = profile3.[End](8)
1248: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1249: stepName = "profile3.Visible"
1250: profile3.Visible = False
1251: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1252: array28 = TypedArray("Profile", New Object() {profile3})
1253: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
1254: stepName = "model.ExtrudedProtrusions.Item"
1255: feature11 = model.ExtrudedProtrusions.Item(1)
1256: stepName = "helpers.EdgeAt"
1257: edge12 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1258: stepName = "helpers.ChamferFace"
1259: face13 = ChamferFace(model, edge12, False)
1260: stepName = "model.Chamfers.AddUnequalSetback"
1261: array29 = TypedArray("Edge", New Object() {edge12})
1262: chamfer14 = model.Chamfers.AddUnequalSetback(face13, 1, array29, 0.001, 0.002)
            Case "P05d"
1264: stepName = "helpers.BasePlane"
1265: plane1 = BasePlane(doc, "XY")
1266: stepName = "doc.ProfileSets.Add"
1267: ps2 = doc.ProfileSets.Add()
1268: stepName = "ps2.Profiles.Add"
1269: profile3 = ps2.Profiles.Add(plane1)
1270: stepName = "profile3.Lines2d.AddBy2Points"
1271: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1272: stepName = "profile3.Lines2d.AddBy2Points"
1273: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1274: stepName = "profile3.Lines2d.AddBy2Points"
1275: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1276: stepName = "profile3.Lines2d.AddBy2Points"
1277: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1278: stepName = "profile3.Relations2d.AddKeypoint"
1279: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1280: stepName = "profile3.Relations2d.AddKeypoint"
1281: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1282: stepName = "profile3.Relations2d.AddKeypoint"
1283: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1284: stepName = "profile3.Relations2d.AddKeypoint"
1285: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1286: stepName = "profile3.Relations2d.AddFix"
1287: profile3.Relations2d.AddFix(line4)
1288: stepName = "profile3.Relations2d.AddFix"
1289: profile3.Relations2d.AddFix(line6)
1290: stepName = "profile3.Dimensions.Constraint"
1291: profile3.Dimensions.Constraint = False
1292: stepName = "profile3.Dimensions.AddLength"
1293: dimension8 = profile3.Dimensions.AddLength(line4)
1294: stepName = "profile3.Dimensions.AddLength"
1295: dimension9 = profile3.Dimensions.AddLength(line5)
1296: stepName = "profile3.End"
1297: validation10 = profile3.[End](8)
1298: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1299: stepName = "profile3.Visible"
1300: profile3.Visible = False
1301: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1302: array30 = TypedArray("Profile", New Object() {profile3})
1303: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
1304: stepName = "model.ExtrudedProtrusions.Item"
1305: feature11 = model.ExtrudedProtrusions.Item(1)
1306: stepName = "helpers.EdgeAt"
1307: edge12 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1308: stepName = "helpers.ChamferFace"
1309: face13 = ChamferFace(model, edge12, True)
1310: stepName = "model.Chamfers.AddUnequalSetback"
1311: array31 = TypedArray("Edge", New Object() {edge12})
1312: chamfer14 = model.Chamfers.AddUnequalSetback(face13, 1, array31, 0.001, 0.002)
            Case "P05e"
1314: stepName = "helpers.BasePlane"
1315: plane1 = BasePlane(doc, "XY")
1316: stepName = "doc.ProfileSets.Add"
1317: ps2 = doc.ProfileSets.Add()
1318: stepName = "ps2.Profiles.Add"
1319: profile3 = ps2.Profiles.Add(plane1)
1320: stepName = "profile3.Lines2d.AddBy2Points"
1321: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1322: stepName = "profile3.Lines2d.AddBy2Points"
1323: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1324: stepName = "profile3.Lines2d.AddBy2Points"
1325: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1326: stepName = "profile3.Lines2d.AddBy2Points"
1327: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1328: stepName = "profile3.Relations2d.AddKeypoint"
1329: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1330: stepName = "profile3.Relations2d.AddKeypoint"
1331: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1332: stepName = "profile3.Relations2d.AddKeypoint"
1333: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1334: stepName = "profile3.Relations2d.AddKeypoint"
1335: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1336: stepName = "profile3.Relations2d.AddFix"
1337: profile3.Relations2d.AddFix(line4)
1338: stepName = "profile3.Relations2d.AddFix"
1339: profile3.Relations2d.AddFix(line6)
1340: stepName = "profile3.Dimensions.Constraint"
1341: profile3.Dimensions.Constraint = False
1342: stepName = "profile3.Dimensions.AddLength"
1343: dimension8 = profile3.Dimensions.AddLength(line4)
1344: stepName = "profile3.Dimensions.AddLength"
1345: dimension9 = profile3.Dimensions.AddLength(line5)
1346: stepName = "profile3.End"
1347: validation10 = profile3.[End](8)
1348: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1349: stepName = "profile3.Visible"
1350: profile3.Visible = False
1351: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1352: array32 = TypedArray("Profile", New Object() {profile3})
1353: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
1354: stepName = "model.ExtrudedProtrusions.Item"
1355: feature11 = model.ExtrudedProtrusions.Item(1)
1356: stepName = "helpers.EdgeAt"
1357: edge12 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1358: stepName = "helpers.FaceAt"
1359: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1360: stepName = "model.Chamfers.AddSetbackAngle"
1361: array33 = TypedArray("Edge", New Object() {edge12})
1362: chamfer14 = model.Chamfers.AddSetbackAngle(face13, 1, array33, 0.002, 0.5235987755982988)
            Case "P05f"
1364: stepName = "helpers.BasePlane"
1365: plane1 = BasePlane(doc, "XY")
1366: stepName = "doc.ProfileSets.Add"
1367: ps2 = doc.ProfileSets.Add()
1368: stepName = "ps2.Profiles.Add"
1369: profile3 = ps2.Profiles.Add(plane1)
1370: stepName = "profile3.Lines2d.AddBy2Points"
1371: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1372: stepName = "profile3.Lines2d.AddBy2Points"
1373: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1374: stepName = "profile3.Lines2d.AddBy2Points"
1375: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1376: stepName = "profile3.Lines2d.AddBy2Points"
1377: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1378: stepName = "profile3.Relations2d.AddKeypoint"
1379: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1380: stepName = "profile3.Relations2d.AddKeypoint"
1381: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1382: stepName = "profile3.Relations2d.AddKeypoint"
1383: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1384: stepName = "profile3.Relations2d.AddKeypoint"
1385: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1386: stepName = "profile3.Relations2d.AddFix"
1387: profile3.Relations2d.AddFix(line4)
1388: stepName = "profile3.Relations2d.AddFix"
1389: profile3.Relations2d.AddFix(line6)
1390: stepName = "profile3.Dimensions.Constraint"
1391: profile3.Dimensions.Constraint = False
1392: stepName = "profile3.Dimensions.AddLength"
1393: dimension8 = profile3.Dimensions.AddLength(line4)
1394: stepName = "profile3.Dimensions.AddLength"
1395: dimension9 = profile3.Dimensions.AddLength(line5)
1396: stepName = "profile3.End"
1397: validation10 = profile3.[End](8)
1398: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1399: stepName = "profile3.Visible"
1400: profile3.Visible = False
1401: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1402: array34 = TypedArray("Profile", New Object() {profile3})
1403: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
1404: stepName = "model.ExtrudedProtrusions.Item"
1405: feature11 = model.ExtrudedProtrusions.Item(1)
1406: stepName = "helpers.EdgeAt"
1407: edge12 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1408: stepName = "helpers.FaceAt"
1409: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1410: stepName = "helpers.OtherFace"
1411: face14 = OtherFace(model, edge12, face13)
1412: stepName = "model.Chamfers.AddSetbackAngle"
1413: array35 = TypedArray("Edge", New Object() {edge12})
1414: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array35, 0.002, 0.5235987755982988)
            Case "P06a"
1416: stepName = "helpers.BasePlane"
1417: plane1 = BasePlane(doc, "XY")
1418: stepName = "doc.ProfileSets.Add"
1419: ps2 = doc.ProfileSets.Add()
1420: stepName = "ps2.Profiles.Add"
1421: profile3 = ps2.Profiles.Add(plane1)
1422: stepName = "profile3.Lines2d.AddBy2Points"
1423: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1424: stepName = "profile3.Lines2d.AddBy2Points"
1425: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1426: stepName = "profile3.Lines2d.AddBy2Points"
1427: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1428: stepName = "profile3.Lines2d.AddBy2Points"
1429: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1430: stepName = "profile3.Relations2d.AddKeypoint"
1431: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1432: stepName = "profile3.Relations2d.AddKeypoint"
1433: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1434: stepName = "profile3.Relations2d.AddKeypoint"
1435: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1436: stepName = "profile3.Relations2d.AddKeypoint"
1437: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1438: stepName = "profile3.Relations2d.AddFix"
1439: profile3.Relations2d.AddFix(line4)
1440: stepName = "profile3.Relations2d.AddFix"
1441: profile3.Relations2d.AddFix(line6)
1442: stepName = "profile3.Dimensions.Constraint"
1443: profile3.Dimensions.Constraint = False
1444: stepName = "profile3.Dimensions.AddLength"
1445: dimension8 = profile3.Dimensions.AddLength(line4)
1446: stepName = "profile3.Dimensions.AddLength"
1447: dimension9 = profile3.Dimensions.AddLength(line5)
1448: stepName = "profile3.End"
1449: validation10 = profile3.[End](8)
1450: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1451: stepName = "profile3.Visible"
1452: profile3.Visible = False
1453: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1454: array36 = TypedArray("Profile", New Object() {profile3})
1455: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
1456: stepName = "model.ExtrudedProtrusions.Item"
1457: feature11 = model.ExtrudedProtrusions.Item(1)
1458: stepName = "helpers.FaceAt"
1459: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1460: stepName = "model.Thinwalls.Add"
1461: array37 = TypedArray("Face", New Object() {face13})
1462: thinwall12 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
            Case "P06b"
1464: stepName = "helpers.BasePlane"
1465: plane1 = BasePlane(doc, "XY")
1466: stepName = "doc.ProfileSets.Add"
1467: ps2 = doc.ProfileSets.Add()
1468: stepName = "ps2.Profiles.Add"
1469: profile3 = ps2.Profiles.Add(plane1)
1470: stepName = "profile3.Lines2d.AddBy2Points"
1471: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1472: stepName = "profile3.Lines2d.AddBy2Points"
1473: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1474: stepName = "profile3.Lines2d.AddBy2Points"
1475: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1476: stepName = "profile3.Lines2d.AddBy2Points"
1477: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1478: stepName = "profile3.Relations2d.AddKeypoint"
1479: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1480: stepName = "profile3.Relations2d.AddKeypoint"
1481: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1482: stepName = "profile3.Relations2d.AddKeypoint"
1483: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1484: stepName = "profile3.Relations2d.AddKeypoint"
1485: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1486: stepName = "profile3.Relations2d.AddFix"
1487: profile3.Relations2d.AddFix(line4)
1488: stepName = "profile3.Relations2d.AddFix"
1489: profile3.Relations2d.AddFix(line6)
1490: stepName = "profile3.Dimensions.Constraint"
1491: profile3.Dimensions.Constraint = False
1492: stepName = "profile3.Dimensions.AddLength"
1493: dimension8 = profile3.Dimensions.AddLength(line4)
1494: stepName = "profile3.Dimensions.AddLength"
1495: dimension9 = profile3.Dimensions.AddLength(line5)
1496: stepName = "profile3.End"
1497: validation10 = profile3.[End](8)
1498: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1499: stepName = "profile3.Visible"
1500: profile3.Visible = False
1501: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1502: array38 = TypedArray("Profile", New Object() {profile3})
1503: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
1504: stepName = "model.ExtrudedProtrusions.Item"
1505: feature11 = model.ExtrudedProtrusions.Item(1)
1506: stepName = "helpers.FaceAt"
1507: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1508: stepName = "model.Thinwalls.Add"
1509: array39 = TypedArray("Face", New Object() {face13})
1510: thinwall12 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
            Case "P07a"
1512: stepName = "helpers.BasePlane"
1513: plane1 = BasePlane(doc, "XY")
1514: stepName = "doc.ProfileSets.Add"
1515: ps2 = doc.ProfileSets.Add()
1516: stepName = "ps2.Profiles.Add"
1517: profile3 = ps2.Profiles.Add(plane1)
1518: stepName = "profile3.Lines2d.AddBy2Points"
1519: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
1520: stepName = "profile3.Lines2d.AddBy2Points"
1521: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
1522: stepName = "profile3.Lines2d.AddBy2Points"
1523: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
1524: stepName = "profile3.Lines2d.AddBy2Points"
1525: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
1526: stepName = "profile3.Relations2d.AddKeypoint"
1527: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1528: stepName = "profile3.Relations2d.AddKeypoint"
1529: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1530: stepName = "profile3.Relations2d.AddKeypoint"
1531: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1532: stepName = "profile3.Relations2d.AddKeypoint"
1533: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1534: stepName = "profile3.Relations2d.AddFix"
1535: profile3.Relations2d.AddFix(line4)
1536: stepName = "profile3.Relations2d.AddFix"
1537: profile3.Relations2d.AddFix(line6)
1538: stepName = "profile3.Dimensions.Constraint"
1539: profile3.Dimensions.Constraint = False
1540: stepName = "profile3.Dimensions.AddLength"
1541: dimension8 = profile3.Dimensions.AddLength(line4)
1542: stepName = "profile3.Dimensions.AddLength"
1543: dimension9 = profile3.Dimensions.AddLength(line5)
1544: stepName = "profile3.End"
1545: validation10 = profile3.[End](8)
1546: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1547: stepName = "profile3.Visible"
1548: profile3.Visible = False
1549: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1550: array40 = TypedArray("Profile", New Object() {profile3})
1551: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
1552: stepName = "model.ExtrudedProtrusions.Item"
1553: feature11 = model.ExtrudedProtrusions.Item(1)
1554: stepName = "helpers.FaceAt"
1555: face12 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
1556: stepName = "doc.RefPlanes.AddParallelByDistance"
1557: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1558: stepName = "doc.ProfileSets.Add"
1559: ps14 = doc.ProfileSets.Add()
1560: stepName = "ps14.Profiles.Add"
1561: profile15 = ps14.Profiles.Add(plane13)
1562: stepName = "profile15.Holes2d.Add"
1563: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.005, 0.005, 0.005, 0), Coordinate(profile15, 0.005, 0.005, 0.005, 1))
1564: stepName = "profile15.End"
1565: validation17 = profile15.[End](1)
1566: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
1567: stepName = "profile15.Visible"
1568: profile15.Visible = False
1569: stepName = "doc.HoleDataCollection.Add"
1570: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
1571: stepName = "model.Holes.AddThroughAll"
1572: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
1573: stepName = "helpers.BasePlane"
1574: plane20 = BasePlane(doc, "XY")
1575: stepName = "model.Patterns.AddByRectangular"
1576: array41 = TypedArray("Hole", New Object() {hole19})
1577: pattern21 = model.Patterns.AddByRectangular(1, array41, plane20, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
            Case "P07b"
1579: stepName = "helpers.BasePlane"
1580: plane1 = BasePlane(doc, "XY")
1581: stepName = "doc.ProfileSets.Add"
1582: ps2 = doc.ProfileSets.Add()
1583: stepName = "ps2.Profiles.Add"
1584: profile3 = ps2.Profiles.Add(plane1)
1585: stepName = "profile3.Lines2d.AddBy2Points"
1586: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
1587: stepName = "profile3.Lines2d.AddBy2Points"
1588: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
1589: stepName = "profile3.Lines2d.AddBy2Points"
1590: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
1591: stepName = "profile3.Lines2d.AddBy2Points"
1592: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
1593: stepName = "profile3.Relations2d.AddKeypoint"
1594: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1595: stepName = "profile3.Relations2d.AddKeypoint"
1596: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1597: stepName = "profile3.Relations2d.AddKeypoint"
1598: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1599: stepName = "profile3.Relations2d.AddKeypoint"
1600: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1601: stepName = "profile3.Relations2d.AddFix"
1602: profile3.Relations2d.AddFix(line4)
1603: stepName = "profile3.Relations2d.AddFix"
1604: profile3.Relations2d.AddFix(line6)
1605: stepName = "profile3.Dimensions.Constraint"
1606: profile3.Dimensions.Constraint = False
1607: stepName = "profile3.Dimensions.AddLength"
1608: dimension8 = profile3.Dimensions.AddLength(line4)
1609: stepName = "profile3.Dimensions.AddLength"
1610: dimension9 = profile3.Dimensions.AddLength(line5)
1611: stepName = "profile3.End"
1612: validation10 = profile3.[End](8)
1613: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1614: stepName = "profile3.Visible"
1615: profile3.Visible = False
1616: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1617: array42 = TypedArray("Profile", New Object() {profile3})
1618: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
1619: stepName = "model.ExtrudedProtrusions.Item"
1620: feature11 = model.ExtrudedProtrusions.Item(1)
1621: stepName = "helpers.FaceAt"
1622: face12 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
1623: stepName = "doc.RefPlanes.AddParallelByDistance"
1624: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1625: stepName = "doc.ProfileSets.Add"
1626: ps14 = doc.ProfileSets.Add()
1627: stepName = "ps14.Profiles.Add"
1628: profile15 = ps14.Profiles.Add(plane13)
1629: stepName = "profile15.Holes2d.Add"
1630: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.005, 0.005, 0.005, 0), Coordinate(profile15, 0.005, 0.005, 0.005, 1))
1631: stepName = "profile15.End"
1632: validation17 = profile15.[End](1)
1633: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
1634: stepName = "profile15.Visible"
1635: profile15.Visible = False
1636: stepName = "doc.HoleDataCollection.Add"
1637: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
1638: stepName = "model.Holes.AddThroughAll"
1639: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
1640: stepName = "helpers.BasePlane"
1641: plane20 = BasePlane(doc, "XY")
1642: stepName = "model.Patterns.AddByRectangular"
1643: array43 = TypedArray("Hole", New Object() {hole19})
1644: pattern21 = model.Patterns.AddByRectangular(1, array43, plane20, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
            Case "P08a"
1646: stepName = "helpers.BasePlane"
1647: plane1 = BasePlane(doc, "XY")
1648: stepName = "doc.ProfileSets.Add"
1649: ps2 = doc.ProfileSets.Add()
1650: stepName = "ps2.Profiles.Add"
1651: profile3 = ps2.Profiles.Add(plane1)
1652: stepName = "profile3.Circles2d.AddByCenterRadius"
1653: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
1654: stepName = "profile3.Relations2d.AddFix"
1655: profile3.Relations2d.AddFix(circle4)
1656: stepName = "profile3.Dimensions.Constraint"
1657: profile3.Dimensions.Constraint = False
1658: stepName = "profile3.Dimensions.AddCircularDiameter"
1659: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
1660: stepName = "profile3.End"
1661: validation6 = profile3.[End](8)
1662: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
1663: stepName = "profile3.Visible"
1664: profile3.Visible = False
1665: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1666: array44 = TypedArray("Profile", New Object() {profile3})
1667: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
1668: stepName = "model.ExtrudedProtrusions.Item"
1669: feature7 = model.ExtrudedProtrusions.Item(1)
1670: stepName = "helpers.FaceAt"
1671: face8 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
1672: stepName = "doc.RefPlanes.AddParallelByDistance"
1673: plane9 = doc.RefPlanes.AddParallelByDistance(face8, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1674: stepName = "doc.ProfileSets.Add"
1675: ps10 = doc.ProfileSets.Add()
1676: stepName = "ps10.Profiles.Add"
1677: profile11 = ps10.Profiles.Add(plane9)
1678: stepName = "profile11.Holes2d.Add"
1679: point12 = profile11.Holes2d.Add(Coordinate(profile11, 0.02, 0.0, 0.005, 0), Coordinate(profile11, 0.02, 0.0, 0.005, 1))
1680: stepName = "profile11.End"
1681: validation13 = profile11.[End](1)
1682: If CInt(validation13) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation13))
1683: stepName = "profile11.Visible"
1684: profile11.Visible = False
1685: stepName = "doc.HoleDataCollection.Add"
1686: holedata14 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
1687: stepName = "model.Holes.AddThroughAll"
1688: hole15 = model.Holes.AddThroughAll(profile11, 1, holedata14)
1689: stepName = "helpers.BasePlane"
1690: plane16 = BasePlane(doc, "XY")
1691: stepName = "model.Patterns.AddByCircular"
1692: array45 = TypedArray("Hole", New Object() {hole15})
1693: array46 = TypedArray("Double", New Object() {0, 0, 0})
1694: pattern17 = model.Patterns.AddByCircular(1, array45, plane16, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
            Case "P08b"
1696: stepName = "helpers.BasePlane"
1697: plane1 = BasePlane(doc, "XY")
1698: stepName = "doc.ProfileSets.Add"
1699: ps2 = doc.ProfileSets.Add()
1700: stepName = "ps2.Profiles.Add"
1701: profile3 = ps2.Profiles.Add(plane1)
1702: stepName = "profile3.Circles2d.AddByCenterRadius"
1703: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
1704: stepName = "profile3.Relations2d.AddFix"
1705: profile3.Relations2d.AddFix(circle4)
1706: stepName = "profile3.Dimensions.Constraint"
1707: profile3.Dimensions.Constraint = False
1708: stepName = "profile3.Dimensions.AddCircularDiameter"
1709: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
1710: stepName = "profile3.End"
1711: validation6 = profile3.[End](8)
1712: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
1713: stepName = "profile3.Visible"
1714: profile3.Visible = False
1715: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1716: array47 = TypedArray("Profile", New Object() {profile3})
1717: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
1718: stepName = "model.ExtrudedProtrusions.Item"
1719: feature7 = model.ExtrudedProtrusions.Item(1)
1720: stepName = "helpers.FaceAt"
1721: face8 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
1722: stepName = "doc.RefPlanes.AddParallelByDistance"
1723: plane9 = doc.RefPlanes.AddParallelByDistance(face8, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1724: stepName = "doc.ProfileSets.Add"
1725: ps10 = doc.ProfileSets.Add()
1726: stepName = "ps10.Profiles.Add"
1727: profile11 = ps10.Profiles.Add(plane9)
1728: stepName = "profile11.Holes2d.Add"
1729: point12 = profile11.Holes2d.Add(Coordinate(profile11, 0.02, 0.0, 0.005, 0), Coordinate(profile11, 0.02, 0.0, 0.005, 1))
1730: stepName = "profile11.End"
1731: validation13 = profile11.[End](1)
1732: If CInt(validation13) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation13))
1733: stepName = "profile11.Visible"
1734: profile11.Visible = False
1735: stepName = "doc.HoleDataCollection.Add"
1736: holedata14 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
1737: stepName = "model.Holes.AddThroughAll"
1738: hole15 = model.Holes.AddThroughAll(profile11, 1, holedata14)
1739: stepName = "helpers.BasePlane"
1740: plane16 = BasePlane(doc, "XY")
1741: stepName = "model.Patterns.AddByCircular"
1742: array48 = TypedArray("Hole", New Object() {hole15})
1743: array49 = TypedArray("Double", New Object() {0, 0, 0})
1744: pattern17 = model.Patterns.AddByCircular(1, array48, plane16, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
            Case "P09a"
1746: stepName = "helpers.BasePlane"
1747: plane1 = BasePlane(doc, "XY")
1748: stepName = "doc.ProfileSets.Add"
1749: ps2 = doc.ProfileSets.Add()
1750: stepName = "ps2.Profiles.Add"
1751: profile3 = ps2.Profiles.Add(plane1)
1752: stepName = "profile3.Lines2d.AddBy2Points"
1753: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1754: stepName = "profile3.Lines2d.AddBy2Points"
1755: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1756: stepName = "profile3.Lines2d.AddBy2Points"
1757: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1758: stepName = "profile3.Lines2d.AddBy2Points"
1759: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1760: stepName = "profile3.Relations2d.AddKeypoint"
1761: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1762: stepName = "profile3.Relations2d.AddKeypoint"
1763: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1764: stepName = "profile3.Relations2d.AddKeypoint"
1765: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1766: stepName = "profile3.Relations2d.AddKeypoint"
1767: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1768: stepName = "profile3.Relations2d.AddFix"
1769: profile3.Relations2d.AddFix(line4)
1770: stepName = "profile3.Relations2d.AddFix"
1771: profile3.Relations2d.AddFix(line6)
1772: stepName = "profile3.Dimensions.Constraint"
1773: profile3.Dimensions.Constraint = False
1774: stepName = "profile3.Dimensions.AddLength"
1775: dimension8 = profile3.Dimensions.AddLength(line4)
1776: stepName = "profile3.Dimensions.AddLength"
1777: dimension9 = profile3.Dimensions.AddLength(line5)
1778: stepName = "profile3.End"
1779: validation10 = profile3.[End](8)
1780: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1781: stepName = "profile3.Visible"
1782: profile3.Visible = False
1783: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1784: array50 = TypedArray("Profile", New Object() {profile3})
1785: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
1786: stepName = "model.ExtrudedProtrusions.Item"
1787: feature11 = model.ExtrudedProtrusions.Item(1)
1788: stepName = "helpers.FaceAt"
1789: face12 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
1790: stepName = "doc.RefPlanes.AddParallelByDistance"
1791: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1792: stepName = "doc.ProfileSets.Add"
1793: ps14 = doc.ProfileSets.Add()
1794: stepName = "ps14.Profiles.Add"
1795: profile15 = ps14.Profiles.Add(plane13)
1796: stepName = "profile15.Lines2d.AddBy2Points"
1797: line16 = profile15.Lines2d.AddBy2Points(Coordinate(profile15, -0.0025, 0.015, 0.0025, 0), Coordinate(profile15, -0.0025, 0.015, 0.0025, 1), Coordinate(profile15, 0.0025, 0.015, 0.0025, 0), Coordinate(profile15, 0.0025, 0.015, 0.0025, 1))
1798: stepName = "profile15.Lines2d.AddBy2Points"
1799: line17 = profile15.Lines2d.AddBy2Points(Coordinate(profile15, 0.0025, 0.015, 0.0025, 0), Coordinate(profile15, 0.0025, 0.015, 0.0025, 1), Coordinate(profile15, 0.0025, 0.015, 0.0075, 0), Coordinate(profile15, 0.0025, 0.015, 0.0075, 1))
1800: stepName = "profile15.Lines2d.AddBy2Points"
1801: line18 = profile15.Lines2d.AddBy2Points(Coordinate(profile15, 0.0025, 0.015, 0.0075, 0), Coordinate(profile15, 0.0025, 0.015, 0.0075, 1), Coordinate(profile15, -0.0025, 0.015, 0.0075, 0), Coordinate(profile15, -0.0025, 0.015, 0.0075, 1))
1802: stepName = "profile15.Lines2d.AddBy2Points"
1803: line19 = profile15.Lines2d.AddBy2Points(Coordinate(profile15, -0.0025, 0.015, 0.0075, 0), Coordinate(profile15, -0.0025, 0.015, 0.0075, 1), Coordinate(profile15, -0.0025, 0.015, 0.0025, 0), Coordinate(profile15, -0.0025, 0.015, 0.0025, 1))
1804: stepName = "profile15.Relations2d.AddKeypoint"
1805: profile15.Relations2d.AddKeypoint(line16, 1, line17, 0)
1806: stepName = "profile15.Relations2d.AddKeypoint"
1807: profile15.Relations2d.AddKeypoint(line17, 1, line18, 0)
1808: stepName = "profile15.Relations2d.AddKeypoint"
1809: profile15.Relations2d.AddKeypoint(line18, 1, line19, 0)
1810: stepName = "profile15.Relations2d.AddKeypoint"
1811: profile15.Relations2d.AddKeypoint(line19, 1, line16, 0)
1812: stepName = "profile15.Relations2d.AddFix"
1813: profile15.Relations2d.AddFix(line16)
1814: stepName = "profile15.Relations2d.AddFix"
1815: profile15.Relations2d.AddFix(line18)
1816: stepName = "profile15.Dimensions.Constraint"
1817: profile15.Dimensions.Constraint = False
1818: stepName = "profile15.Dimensions.AddLength"
1819: dimension20 = profile15.Dimensions.AddLength(line16)
1820: stepName = "profile15.Dimensions.AddLength"
1821: dimension21 = profile15.Dimensions.AddLength(line17)
1822: stepName = "profile15.End"
1823: validation22 = profile15.[End](1)
1824: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
1825: stepName = "profile15.Visible"
1826: profile15.Visible = False
1827: stepName = "model.ExtrudedProtrusions.AddFinite"
1828: feature23 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 1, 2), 0.005)
1829: stepName = "helpers.BasePlane"
1830: plane25 = BasePlane(doc, "XZ")
1831: stepName = "model.MirrorCopies.Add"
1832: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature23})
1833: mirror24 = model.MirrorCopies.Add(plane25, 1, array51)
            Case "P09b"
1835: stepName = "helpers.BasePlane"
1836: plane1 = BasePlane(doc, "XY")
1837: stepName = "doc.ProfileSets.Add"
1838: ps2 = doc.ProfileSets.Add()
1839: stepName = "ps2.Profiles.Add"
1840: profile3 = ps2.Profiles.Add(plane1)
1841: stepName = "profile3.Lines2d.AddBy2Points"
1842: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1843: stepName = "profile3.Lines2d.AddBy2Points"
1844: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1845: stepName = "profile3.Lines2d.AddBy2Points"
1846: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1847: stepName = "profile3.Lines2d.AddBy2Points"
1848: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1849: stepName = "profile3.Relations2d.AddKeypoint"
1850: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1851: stepName = "profile3.Relations2d.AddKeypoint"
1852: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1853: stepName = "profile3.Relations2d.AddKeypoint"
1854: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1855: stepName = "profile3.Relations2d.AddKeypoint"
1856: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1857: stepName = "profile3.Relations2d.AddFix"
1858: profile3.Relations2d.AddFix(line4)
1859: stepName = "profile3.Relations2d.AddFix"
1860: profile3.Relations2d.AddFix(line6)
1861: stepName = "profile3.Dimensions.Constraint"
1862: profile3.Dimensions.Constraint = False
1863: stepName = "profile3.Dimensions.AddLength"
1864: dimension8 = profile3.Dimensions.AddLength(line4)
1865: stepName = "profile3.Dimensions.AddLength"
1866: dimension9 = profile3.Dimensions.AddLength(line5)
1867: stepName = "profile3.End"
1868: validation10 = profile3.[End](8)
1869: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1870: stepName = "profile3.Visible"
1871: profile3.Visible = False
1872: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1873: array52 = TypedArray("Profile", New Object() {profile3})
1874: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
1875: stepName = "model.ExtrudedProtrusions.Item"
1876: feature11 = model.ExtrudedProtrusions.Item(1)
1877: stepName = "helpers.FaceAt"
1878: face12 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
1879: stepName = "doc.RefPlanes.AddParallelByDistance"
1880: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1881: stepName = "doc.ProfileSets.Add"
1882: ps14 = doc.ProfileSets.Add()
1883: stepName = "ps14.Profiles.Add"
1884: profile15 = ps14.Profiles.Add(plane13)
1885: stepName = "profile15.Lines2d.AddBy2Points"
1886: line16 = profile15.Lines2d.AddBy2Points(Coordinate(profile15, -0.003, 0.015, 0.0025, 0), Coordinate(profile15, -0.003, 0.015, 0.0025, 1), Coordinate(profile15, 0.003, 0.015, 0.0025, 0), Coordinate(profile15, 0.003, 0.015, 0.0025, 1))
1887: stepName = "profile15.Lines2d.AddBy2Points"
1888: line17 = profile15.Lines2d.AddBy2Points(Coordinate(profile15, 0.003, 0.015, 0.0025, 0), Coordinate(profile15, 0.003, 0.015, 0.0025, 1), Coordinate(profile15, 0.003, 0.015, 0.0075, 0), Coordinate(profile15, 0.003, 0.015, 0.0075, 1))
1889: stepName = "profile15.Lines2d.AddBy2Points"
1890: line18 = profile15.Lines2d.AddBy2Points(Coordinate(profile15, 0.003, 0.015, 0.0075, 0), Coordinate(profile15, 0.003, 0.015, 0.0075, 1), Coordinate(profile15, -0.003, 0.015, 0.0075, 0), Coordinate(profile15, -0.003, 0.015, 0.0075, 1))
1891: stepName = "profile15.Lines2d.AddBy2Points"
1892: line19 = profile15.Lines2d.AddBy2Points(Coordinate(profile15, -0.003, 0.015, 0.0075, 0), Coordinate(profile15, -0.003, 0.015, 0.0075, 1), Coordinate(profile15, -0.003, 0.015, 0.0025, 0), Coordinate(profile15, -0.003, 0.015, 0.0025, 1))
1893: stepName = "profile15.Relations2d.AddKeypoint"
1894: profile15.Relations2d.AddKeypoint(line16, 1, line17, 0)
1895: stepName = "profile15.Relations2d.AddKeypoint"
1896: profile15.Relations2d.AddKeypoint(line17, 1, line18, 0)
1897: stepName = "profile15.Relations2d.AddKeypoint"
1898: profile15.Relations2d.AddKeypoint(line18, 1, line19, 0)
1899: stepName = "profile15.Relations2d.AddKeypoint"
1900: profile15.Relations2d.AddKeypoint(line19, 1, line16, 0)
1901: stepName = "profile15.Relations2d.AddFix"
1902: profile15.Relations2d.AddFix(line16)
1903: stepName = "profile15.Relations2d.AddFix"
1904: profile15.Relations2d.AddFix(line18)
1905: stepName = "profile15.Dimensions.Constraint"
1906: profile15.Dimensions.Constraint = False
1907: stepName = "profile15.Dimensions.AddLength"
1908: dimension20 = profile15.Dimensions.AddLength(line16)
1909: stepName = "profile15.Dimensions.AddLength"
1910: dimension21 = profile15.Dimensions.AddLength(line17)
1911: stepName = "profile15.End"
1912: validation22 = profile15.[End](1)
1913: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
1914: stepName = "profile15.Visible"
1915: profile15.Visible = False
1916: stepName = "model.ExtrudedProtrusions.AddFinite"
1917: feature23 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 1, 2), 0.005)
1918: stepName = "helpers.BasePlane"
1919: plane25 = BasePlane(doc, "XZ")
1920: stepName = "model.MirrorCopies.Add"
1921: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature23})
1922: mirror24 = model.MirrorCopies.Add(plane25, 1, array53)
            Case "P10a"
1924: stepName = "helpers.BasePlane"
1925: plane1 = BasePlane(doc, "XY")
1926: stepName = "doc.ProfileSets.Add"
1927: ps2 = doc.ProfileSets.Add()
1928: stepName = "ps2.Profiles.Add"
1929: profile3 = ps2.Profiles.Add(plane1)
1930: stepName = "profile3.Lines2d.AddBy2Points"
1931: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1932: stepName = "profile3.Relations2d.AddFix"
1933: profile3.Relations2d.AddFix(line4)
1934: stepName = "profile3.Dimensions.Constraint"
1935: profile3.Dimensions.Constraint = False
1936: stepName = "profile3.Dimensions.AddLength"
1937: dimension5 = profile3.Dimensions.AddLength(line4)
1938: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
1939: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
1940: stepName = "profile3.Relations2d.AddFix"
1941: profile3.Relations2d.AddFix(arc6)
1942: stepName = "profile3.Dimensions.Constraint"
1943: profile3.Dimensions.Constraint = False
1944: stepName = "profile3.Dimensions.AddCircularDiameter"
1945: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
1946: stepName = "profile3.Lines2d.AddBy2Points"
1947: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
1948: stepName = "profile3.Relations2d.AddFix"
1949: profile3.Relations2d.AddFix(line8)
1950: stepName = "profile3.Dimensions.Constraint"
1951: profile3.Dimensions.Constraint = False
1952: stepName = "profile3.Dimensions.AddLength"
1953: dimension9 = profile3.Dimensions.AddLength(line8)
1954: stepName = "profile3.End"
1955: validation10 = profile3.[End](8)
1956: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1957: stepName = "profile3.Visible"
1958: profile3.Visible = False
1959: stepName = "helpers.BasePlane"
1960: plane11 = BasePlane(doc, "YZ")
1961: stepName = "doc.ProfileSets.Add"
1962: ps12 = doc.ProfileSets.Add()
1963: stepName = "ps12.Profiles.Add"
1964: profile13 = ps12.Profiles.Add(plane11)
1965: stepName = "profile13.Circles2d.AddByCenterRadius"
1966: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
1967: stepName = "profile13.Relations2d.AddFix"
1968: profile13.Relations2d.AddFix(circle14)
1969: stepName = "profile13.Dimensions.Constraint"
1970: profile13.Dimensions.Constraint = False
1971: stepName = "profile13.Dimensions.AddCircularDiameter"
1972: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
1973: stepName = "profile13.End"
1974: validation16 = profile13.[End](1)
1975: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
1976: stepName = "profile13.Visible"
1977: profile13.Visible = False
1978: stepName = "doc.Models.AddSweptProtrusion"
1979: array54 = TypedArray("Profile", New Object() {profile3})
1980: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
1981: array56 = TypedArray("Profile", New Object() {profile13})
1982: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
1983: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
1984: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
1985: stepName = "model.SweptProtrusions.Item"
1986: feature17 = model.SweptProtrusions.Item(1)
            Case "P10b"
1988: stepName = "helpers.BasePlane"
1989: plane1 = BasePlane(doc, "XY")
1990: stepName = "doc.ProfileSets.Add"
1991: ps2 = doc.ProfileSets.Add()
1992: stepName = "ps2.Profiles.Add"
1993: profile3 = ps2.Profiles.Add(plane1)
1994: stepName = "profile3.Lines2d.AddBy2Points"
1995: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1996: stepName = "profile3.Relations2d.AddFix"
1997: profile3.Relations2d.AddFix(line4)
1998: stepName = "profile3.Dimensions.Constraint"
1999: profile3.Dimensions.Constraint = False
2000: stepName = "profile3.Dimensions.AddLength"
2001: dimension5 = profile3.Dimensions.AddLength(line4)
2002: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
2003: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
2004: stepName = "profile3.Relations2d.AddFix"
2005: profile3.Relations2d.AddFix(arc6)
2006: stepName = "profile3.Dimensions.Constraint"
2007: profile3.Dimensions.Constraint = False
2008: stepName = "profile3.Dimensions.AddCircularDiameter"
2009: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
2010: stepName = "profile3.Lines2d.AddBy2Points"
2011: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
2012: stepName = "profile3.Relations2d.AddFix"
2013: profile3.Relations2d.AddFix(line8)
2014: stepName = "profile3.Dimensions.Constraint"
2015: profile3.Dimensions.Constraint = False
2016: stepName = "profile3.Dimensions.AddLength"
2017: dimension9 = profile3.Dimensions.AddLength(line8)
2018: stepName = "profile3.End"
2019: validation10 = profile3.[End](8)
2020: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2021: stepName = "profile3.Visible"
2022: profile3.Visible = False
2023: stepName = "helpers.BasePlane"
2024: plane11 = BasePlane(doc, "YZ")
2025: stepName = "doc.ProfileSets.Add"
2026: ps12 = doc.ProfileSets.Add()
2027: stepName = "ps12.Profiles.Add"
2028: profile13 = ps12.Profiles.Add(plane11)
2029: stepName = "profile13.Circles2d.AddByCenterRadius"
2030: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
2031: stepName = "profile13.Relations2d.AddFix"
2032: profile13.Relations2d.AddFix(circle14)
2033: stepName = "profile13.Dimensions.Constraint"
2034: profile13.Dimensions.Constraint = False
2035: stepName = "profile13.Dimensions.AddCircularDiameter"
2036: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
2037: stepName = "profile13.End"
2038: validation16 = profile13.[End](1)
2039: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
2040: stepName = "profile13.Visible"
2041: profile13.Visible = False
2042: stepName = "doc.Models.AddSweptProtrusion"
2043: array59 = TypedArray("Profile", New Object() {profile3})
2044: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2045: array61 = TypedArray("Profile", New Object() {profile13})
2046: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2047: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
2048: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
2049: stepName = "model.SweptProtrusions.Item"
2050: feature17 = model.SweptProtrusions.Item(1)
            Case "P11a"
2052: stepName = "helpers.BasePlane"
2053: plane1 = BasePlane(doc, "XY")
2054: stepName = "doc.ProfileSets.Add"
2055: ps2 = doc.ProfileSets.Add()
2056: stepName = "ps2.Profiles.Add"
2057: profile3 = ps2.Profiles.Add(plane1)
2058: stepName = "profile3.Lines2d.AddBy2Points"
2059: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
2060: stepName = "profile3.Lines2d.AddBy2Points"
2061: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
2062: stepName = "profile3.Lines2d.AddBy2Points"
2063: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
2064: stepName = "profile3.Lines2d.AddBy2Points"
2065: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
2066: stepName = "profile3.Relations2d.AddKeypoint"
2067: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2068: stepName = "profile3.Relations2d.AddKeypoint"
2069: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2070: stepName = "profile3.Relations2d.AddKeypoint"
2071: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2072: stepName = "profile3.Relations2d.AddKeypoint"
2073: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2074: stepName = "profile3.Relations2d.AddFix"
2075: profile3.Relations2d.AddFix(line4)
2076: stepName = "profile3.Relations2d.AddFix"
2077: profile3.Relations2d.AddFix(line6)
2078: stepName = "profile3.Dimensions.Constraint"
2079: profile3.Dimensions.Constraint = False
2080: stepName = "profile3.Dimensions.AddLength"
2081: dimension8 = profile3.Dimensions.AddLength(line4)
2082: stepName = "profile3.Dimensions.AddLength"
2083: dimension9 = profile3.Dimensions.AddLength(line5)
2084: stepName = "profile3.End"
2085: validation10 = profile3.[End](1)
2086: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2087: stepName = "profile3.Visible"
2088: profile3.Visible = False
2089: stepName = "helpers.BasePlane"
2090: plane11 = BasePlane(doc, "XY")
2091: stepName = "doc.RefPlanes.AddParallelByDistance"
2092: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
2093: stepName = "doc.ProfileSets.Add"
2094: ps13 = doc.ProfileSets.Add()
2095: stepName = "ps13.Profiles.Add"
2096: profile14 = ps13.Profiles.Add(plane12)
2097: stepName = "profile14.Circles2d.AddByCenterRadius"
2098: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
2099: stepName = "profile14.Relations2d.AddFix"
2100: profile14.Relations2d.AddFix(circle15)
2101: stepName = "profile14.Dimensions.Constraint"
2102: profile14.Dimensions.Constraint = False
2103: stepName = "profile14.Dimensions.AddCircularDiameter"
2104: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
2105: stepName = "profile14.End"
2106: validation17 = profile14.[End](1)
2107: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
2108: stepName = "profile14.Visible"
2109: profile14.Visible = False
2110: stepName = "doc.Models.AddLoftedProtrusion"
2111: array64 = TypedArray("Profile", New Object() {profile3, profile14})
2112: array65 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2113: array66 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0}), TypedArray("Double", New Object() {0, 0})})
2114: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array64, array65, array66, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
2115: stepName = "model.LoftedProtrusions.Item"
2116: feature18 = model.LoftedProtrusions.Item(1)
            Case "P11b"
2118: stepName = "helpers.BasePlane"
2119: plane1 = BasePlane(doc, "XY")
2120: stepName = "doc.ProfileSets.Add"
2121: ps2 = doc.ProfileSets.Add()
2122: stepName = "ps2.Profiles.Add"
2123: profile3 = ps2.Profiles.Add(plane1)
2124: stepName = "profile3.Lines2d.AddBy2Points"
2125: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
2126: stepName = "profile3.Lines2d.AddBy2Points"
2127: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
2128: stepName = "profile3.Lines2d.AddBy2Points"
2129: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
2130: stepName = "profile3.Lines2d.AddBy2Points"
2131: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
2132: stepName = "profile3.Relations2d.AddKeypoint"
2133: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2134: stepName = "profile3.Relations2d.AddKeypoint"
2135: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2136: stepName = "profile3.Relations2d.AddKeypoint"
2137: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2138: stepName = "profile3.Relations2d.AddKeypoint"
2139: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2140: stepName = "profile3.Relations2d.AddFix"
2141: profile3.Relations2d.AddFix(line4)
2142: stepName = "profile3.Relations2d.AddFix"
2143: profile3.Relations2d.AddFix(line6)
2144: stepName = "profile3.Dimensions.Constraint"
2145: profile3.Dimensions.Constraint = False
2146: stepName = "profile3.Dimensions.AddLength"
2147: dimension8 = profile3.Dimensions.AddLength(line4)
2148: stepName = "profile3.Dimensions.AddLength"
2149: dimension9 = profile3.Dimensions.AddLength(line5)
2150: stepName = "profile3.End"
2151: validation10 = profile3.[End](1)
2152: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2153: stepName = "profile3.Visible"
2154: profile3.Visible = False
2155: stepName = "helpers.BasePlane"
2156: plane11 = BasePlane(doc, "XY")
2157: stepName = "doc.RefPlanes.AddParallelByDistance"
2158: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
2159: stepName = "doc.ProfileSets.Add"
2160: ps13 = doc.ProfileSets.Add()
2161: stepName = "ps13.Profiles.Add"
2162: profile14 = ps13.Profiles.Add(plane12)
2163: stepName = "profile14.Circles2d.AddByCenterRadius"
2164: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
2165: stepName = "profile14.Relations2d.AddFix"
2166: profile14.Relations2d.AddFix(circle15)
2167: stepName = "profile14.Dimensions.Constraint"
2168: profile14.Dimensions.Constraint = False
2169: stepName = "profile14.Dimensions.AddCircularDiameter"
2170: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
2171: stepName = "profile14.End"
2172: validation17 = profile14.[End](1)
2173: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
2174: stepName = "profile14.Visible"
2175: profile14.Visible = False
2176: stepName = "doc.Models.AddLoftedProtrusion"
2177: array67 = TypedArray("Profile", New Object() {profile3, profile14})
2178: array68 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2179: array69 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0}), TypedArray("Double", New Object() {0, 0})})
2180: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array67, array68, array69, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
2181: stepName = "model.LoftedProtrusions.Item"
2182: feature18 = model.LoftedProtrusions.Item(1)
            Case "P13a"
2184: stepName = "helpers.BasePlane"
2185: plane1 = BasePlane(doc, "XY")
2186: stepName = "doc.RefPlanes.AddParallelByDistance"
2187: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
2188: stepName = "doc.ProfileSets.Add"
2189: ps3 = doc.ProfileSets.Add()
2190: stepName = "ps3.Profiles.Add"
2191: profile4 = ps3.Profiles.Add(plane2)
2192: stepName = "profile4.Circles2d.AddByCenterRadius"
2193: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
2194: stepName = "profile4.Relations2d.AddFix"
2195: profile4.Relations2d.AddFix(circle5)
2196: stepName = "profile4.Dimensions.Constraint"
2197: profile4.Dimensions.Constraint = False
2198: stepName = "profile4.Dimensions.AddCircularDiameter"
2199: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
2200: stepName = "profile4.End"
2201: validation7 = profile4.[End](8)
2202: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
2203: stepName = "profile4.Visible"
2204: profile4.Visible = False
2205: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2206: array70 = TypedArray("Profile", New Object() {profile4})
2207: model = doc.Models.AddFiniteExtrudedProtrusion(1, array70, PlaneSide(plane2, 2, 2), 0.005)
2208: stepName = "model.ExtrudedProtrusions.Item"
2209: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
2211: stepName = "helpers.BasePlane"
2212: plane1 = BasePlane(doc, "XY")
2213: stepName = "doc.RefPlanes.AddParallelByDistance"
2214: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
2215: stepName = "doc.ProfileSets.Add"
2216: ps3 = doc.ProfileSets.Add()
2217: stepName = "ps3.Profiles.Add"
2218: profile4 = ps3.Profiles.Add(plane2)
2219: stepName = "profile4.Circles2d.AddByCenterRadius"
2220: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
2221: stepName = "profile4.Relations2d.AddFix"
2222: profile4.Relations2d.AddFix(circle5)
2223: stepName = "profile4.Dimensions.Constraint"
2224: profile4.Dimensions.Constraint = False
2225: stepName = "profile4.Dimensions.AddCircularDiameter"
2226: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
2227: stepName = "profile4.End"
2228: validation7 = profile4.[End](8)
2229: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
2230: stepName = "profile4.Visible"
2231: profile4.Visible = False
2232: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2233: array71 = TypedArray("Profile", New Object() {profile4})
2234: model = doc.Models.AddFiniteExtrudedProtrusion(1, array71, PlaneSide(plane2, 2, 2), 0.005)
2235: stepName = "model.ExtrudedProtrusions.Item"
2236: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "P16a"
2238: stepName = "helpers.BasePlane"
2239: plane1 = BasePlane(doc, "XY")
2240: stepName = "doc.ProfileSets.Add"
2241: ps2 = doc.ProfileSets.Add()
2242: stepName = "ps2.Profiles.Add"
2243: profile3 = ps2.Profiles.Add(plane1)
2244: stepName = "profile3.Circles2d.AddByCenterRadius"
2245: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
2246: stepName = "profile3.Relations2d.AddFix"
2247: profile3.Relations2d.AddFix(circle4)
2248: stepName = "profile3.Dimensions.Constraint"
2249: profile3.Dimensions.Constraint = False
2250: stepName = "profile3.Dimensions.AddCircularDiameter"
2251: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2252: stepName = "profile3.End"
2253: validation6 = profile3.[End](8)
2254: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2255: stepName = "profile3.Visible"
2256: profile3.Visible = False
2257: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2258: array72 = TypedArray("Profile", New Object() {profile3})
2259: model = doc.Models.AddFiniteExtrudedProtrusion(1, array72, PlaneSide(plane1, 2, 2), 0.02)
2260: stepName = "model.ExtrudedProtrusions.Item"
2261: feature7 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
2263: stepName = "helpers.BasePlane"
2264: plane1 = BasePlane(doc, "XY")
2265: stepName = "doc.ProfileSets.Add"
2266: ps2 = doc.ProfileSets.Add()
2267: stepName = "ps2.Profiles.Add"
2268: profile3 = ps2.Profiles.Add(plane1)
2269: stepName = "profile3.Lines2d.AddBy2Points"
2270: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2271: stepName = "profile3.Lines2d.AddBy2Points"
2272: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2273: stepName = "profile3.Lines2d.AddBy2Points"
2274: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2275: stepName = "profile3.Lines2d.AddBy2Points"
2276: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2277: stepName = "profile3.Relations2d.AddKeypoint"
2278: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2279: stepName = "profile3.Relations2d.AddKeypoint"
2280: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2281: stepName = "profile3.Relations2d.AddKeypoint"
2282: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2283: stepName = "profile3.Relations2d.AddKeypoint"
2284: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2285: stepName = "profile3.Relations2d.AddFix"
2286: profile3.Relations2d.AddFix(line4)
2287: stepName = "profile3.Relations2d.AddFix"
2288: profile3.Relations2d.AddFix(line6)
2289: stepName = "profile3.Dimensions.Constraint"
2290: profile3.Dimensions.Constraint = False
2291: stepName = "profile3.Dimensions.AddLength"
2292: dimension8 = profile3.Dimensions.AddLength(line4)
2293: stepName = "profile3.Dimensions.AddLength"
2294: dimension9 = profile3.Dimensions.AddLength(line5)
2295: stepName = "profile3.End"
2296: validation10 = profile3.[End](8)
2297: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2298: stepName = "profile3.Visible"
2299: profile3.Visible = False
2300: stepName = "doc.SetGlobalParameter"
2301: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2302: stepName = "doc.SetGlobalParameter"
2303: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2304: stepName = "doc.SetGlobalParameter"
2305: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2306: stepName = "doc.Models.AddBaseTab"
2307: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
            Case "S01b"
2309: stepName = "helpers.BasePlane"
2310: plane1 = BasePlane(doc, "XY")
2311: stepName = "doc.ProfileSets.Add"
2312: ps2 = doc.ProfileSets.Add()
2313: stepName = "ps2.Profiles.Add"
2314: profile3 = ps2.Profiles.Add(plane1)
2315: stepName = "profile3.Lines2d.AddBy2Points"
2316: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2317: stepName = "profile3.Lines2d.AddBy2Points"
2318: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2319: stepName = "profile3.Lines2d.AddBy2Points"
2320: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2321: stepName = "profile3.Lines2d.AddBy2Points"
2322: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2323: stepName = "profile3.Relations2d.AddKeypoint"
2324: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2325: stepName = "profile3.Relations2d.AddKeypoint"
2326: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2327: stepName = "profile3.Relations2d.AddKeypoint"
2328: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2329: stepName = "profile3.Relations2d.AddKeypoint"
2330: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2331: stepName = "profile3.Relations2d.AddFix"
2332: profile3.Relations2d.AddFix(line4)
2333: stepName = "profile3.Relations2d.AddFix"
2334: profile3.Relations2d.AddFix(line6)
2335: stepName = "profile3.Dimensions.Constraint"
2336: profile3.Dimensions.Constraint = False
2337: stepName = "profile3.Dimensions.AddLength"
2338: dimension8 = profile3.Dimensions.AddLength(line4)
2339: stepName = "profile3.Dimensions.AddLength"
2340: dimension9 = profile3.Dimensions.AddLength(line5)
2341: stepName = "profile3.End"
2342: validation10 = profile3.[End](8)
2343: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2344: stepName = "profile3.Visible"
2345: profile3.Visible = False
2346: stepName = "doc.SetGlobalParameter"
2347: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
2348: stepName = "doc.SetGlobalParameter"
2349: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2350: stepName = "doc.SetGlobalParameter"
2351: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2352: stepName = "doc.Models.AddBaseTab"
2353: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
            Case "S02a"
2355: stepName = "helpers.BasePlane"
2356: plane1 = BasePlane(doc, "XY")
2357: stepName = "doc.ProfileSets.Add"
2358: ps2 = doc.ProfileSets.Add()
2359: stepName = "ps2.Profiles.Add"
2360: profile3 = ps2.Profiles.Add(plane1)
2361: stepName = "profile3.Lines2d.AddBy2Points"
2362: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2363: stepName = "profile3.Lines2d.AddBy2Points"
2364: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2365: stepName = "profile3.Lines2d.AddBy2Points"
2366: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2367: stepName = "profile3.Lines2d.AddBy2Points"
2368: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2369: stepName = "profile3.Relations2d.AddKeypoint"
2370: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2371: stepName = "profile3.Relations2d.AddKeypoint"
2372: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2373: stepName = "profile3.Relations2d.AddKeypoint"
2374: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2375: stepName = "profile3.Relations2d.AddKeypoint"
2376: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2377: stepName = "profile3.Relations2d.AddFix"
2378: profile3.Relations2d.AddFix(line4)
2379: stepName = "profile3.Relations2d.AddFix"
2380: profile3.Relations2d.AddFix(line6)
2381: stepName = "profile3.Dimensions.Constraint"
2382: profile3.Dimensions.Constraint = False
2383: stepName = "profile3.Dimensions.AddLength"
2384: dimension8 = profile3.Dimensions.AddLength(line4)
2385: stepName = "profile3.Dimensions.AddLength"
2386: dimension9 = profile3.Dimensions.AddLength(line5)
2387: stepName = "profile3.End"
2388: validation10 = profile3.[End](8)
2389: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2390: stepName = "profile3.Visible"
2391: profile3.Visible = False
2392: stepName = "doc.SetGlobalParameter"
2393: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2394: stepName = "doc.SetGlobalParameter"
2395: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2396: stepName = "doc.SetGlobalParameter"
2397: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2398: stepName = "doc.Models.AddBaseTab"
2399: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2400: stepName = "helpers.EdgeAt"
2401: edge11 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
2402: stepName = "model.Flanges.Add"
2403: flange12 = model.Flanges.Add(edge11, 2, 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966)
            Case "S02b"
2405: stepName = "helpers.BasePlane"
2406: plane1 = BasePlane(doc, "XY")
2407: stepName = "doc.ProfileSets.Add"
2408: ps2 = doc.ProfileSets.Add()
2409: stepName = "ps2.Profiles.Add"
2410: profile3 = ps2.Profiles.Add(plane1)
2411: stepName = "profile3.Lines2d.AddBy2Points"
2412: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2413: stepName = "profile3.Lines2d.AddBy2Points"
2414: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2415: stepName = "profile3.Lines2d.AddBy2Points"
2416: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2417: stepName = "profile3.Lines2d.AddBy2Points"
2418: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2419: stepName = "profile3.Relations2d.AddKeypoint"
2420: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2421: stepName = "profile3.Relations2d.AddKeypoint"
2422: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2423: stepName = "profile3.Relations2d.AddKeypoint"
2424: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2425: stepName = "profile3.Relations2d.AddKeypoint"
2426: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2427: stepName = "profile3.Relations2d.AddFix"
2428: profile3.Relations2d.AddFix(line4)
2429: stepName = "profile3.Relations2d.AddFix"
2430: profile3.Relations2d.AddFix(line6)
2431: stepName = "profile3.Dimensions.Constraint"
2432: profile3.Dimensions.Constraint = False
2433: stepName = "profile3.Dimensions.AddLength"
2434: dimension8 = profile3.Dimensions.AddLength(line4)
2435: stepName = "profile3.Dimensions.AddLength"
2436: dimension9 = profile3.Dimensions.AddLength(line5)
2437: stepName = "profile3.End"
2438: validation10 = profile3.[End](8)
2439: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2440: stepName = "profile3.Visible"
2441: profile3.Visible = False
2442: stepName = "doc.SetGlobalParameter"
2443: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2444: stepName = "doc.SetGlobalParameter"
2445: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2446: stepName = "doc.SetGlobalParameter"
2447: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2448: stepName = "doc.Models.AddBaseTab"
2449: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2450: stepName = "helpers.EdgeAt"
2451: edge11 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
2452: stepName = "model.Flanges.Add"
2453: flange12 = model.Flanges.Add(edge11, 2, 0.025, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966)
            Case "S02c"
2455: stepName = "helpers.BasePlane"
2456: plane1 = BasePlane(doc, "XY")
2457: stepName = "doc.ProfileSets.Add"
2458: ps2 = doc.ProfileSets.Add()
2459: stepName = "ps2.Profiles.Add"
2460: profile3 = ps2.Profiles.Add(plane1)
2461: stepName = "profile3.Lines2d.AddBy2Points"
2462: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2463: stepName = "profile3.Lines2d.AddBy2Points"
2464: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2465: stepName = "profile3.Lines2d.AddBy2Points"
2466: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2467: stepName = "profile3.Lines2d.AddBy2Points"
2468: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2469: stepName = "profile3.Relations2d.AddKeypoint"
2470: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2471: stepName = "profile3.Relations2d.AddKeypoint"
2472: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2473: stepName = "profile3.Relations2d.AddKeypoint"
2474: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2475: stepName = "profile3.Relations2d.AddKeypoint"
2476: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2477: stepName = "profile3.Relations2d.AddFix"
2478: profile3.Relations2d.AddFix(line4)
2479: stepName = "profile3.Relations2d.AddFix"
2480: profile3.Relations2d.AddFix(line6)
2481: stepName = "profile3.Dimensions.Constraint"
2482: profile3.Dimensions.Constraint = False
2483: stepName = "profile3.Dimensions.AddLength"
2484: dimension8 = profile3.Dimensions.AddLength(line4)
2485: stepName = "profile3.Dimensions.AddLength"
2486: dimension9 = profile3.Dimensions.AddLength(line5)
2487: stepName = "profile3.End"
2488: validation10 = profile3.[End](8)
2489: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2490: stepName = "profile3.Visible"
2491: profile3.Visible = False
2492: stepName = "doc.SetGlobalParameter"
2493: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2494: stepName = "doc.SetGlobalParameter"
2495: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2496: stepName = "doc.SetGlobalParameter"
2497: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2498: stepName = "doc.Models.AddBaseTab"
2499: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2500: stepName = "helpers.EdgeAt"
2501: edge11 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
2502: stepName = "model.Flanges.Add"
2503: flange12 = model.Flanges.Add(edge11, 2, 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.0471975511965976)
            Case "S13a"
2505: stepName = "helpers.BasePlane"
2506: plane1 = BasePlane(doc, "XY")
2507: stepName = "doc.ProfileSets.Add"
2508: ps2 = doc.ProfileSets.Add()
2509: stepName = "ps2.Profiles.Add"
2510: profile3 = ps2.Profiles.Add(plane1)
2511: stepName = "profile3.Lines2d.AddBy2Points"
2512: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2513: stepName = "profile3.Lines2d.AddBy2Points"
2514: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2515: stepName = "profile3.Lines2d.AddBy2Points"
2516: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2517: stepName = "profile3.Lines2d.AddBy2Points"
2518: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2519: stepName = "profile3.Relations2d.AddKeypoint"
2520: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2521: stepName = "profile3.Relations2d.AddKeypoint"
2522: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2523: stepName = "profile3.Relations2d.AddKeypoint"
2524: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2525: stepName = "profile3.Relations2d.AddKeypoint"
2526: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2527: stepName = "profile3.Relations2d.AddFix"
2528: profile3.Relations2d.AddFix(line4)
2529: stepName = "profile3.Relations2d.AddFix"
2530: profile3.Relations2d.AddFix(line6)
2531: stepName = "profile3.Dimensions.Constraint"
2532: profile3.Dimensions.Constraint = False
2533: stepName = "profile3.Dimensions.AddLength"
2534: dimension8 = profile3.Dimensions.AddLength(line4)
2535: stepName = "profile3.Dimensions.AddLength"
2536: dimension9 = profile3.Dimensions.AddLength(line5)
2537: stepName = "profile3.End"
2538: validation10 = profile3.[End](8)
2539: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2540: stepName = "profile3.Visible"
2541: profile3.Visible = False
2542: stepName = "doc.SetGlobalParameter"
2543: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2544: stepName = "doc.SetGlobalParameter"
2545: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2546: stepName = "doc.SetGlobalParameter"
2547: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2548: stepName = "doc.Models.AddBaseTab"
2549: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2550: stepName = "helpers.FaceAt"
2551: face11 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
2552: stepName = "doc.RefPlanes.AddParallelByDistance"
2553: plane12 = doc.RefPlanes.AddParallelByDistance(face11, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2554: stepName = "doc.ProfileSets.Add"
2555: ps13 = doc.ProfileSets.Add()
2556: stepName = "ps13.Profiles.Add"
2557: profile14 = ps13.Profiles.Add(plane12)
2558: stepName = "profile14.Holes2d.Add"
2559: point15 = profile14.Holes2d.Add(Coordinate(profile14, 0.01, 0.01, 0.002, 0), Coordinate(profile14, 0.01, 0.01, 0.002, 1))
2560: stepName = "profile14.End"
2561: validation16 = profile14.[End](1)
2562: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
2563: stepName = "profile14.Visible"
2564: profile14.Visible = False
2565: stepName = "doc.HoleDataCollection.Add"
2566: holedata17 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2567: stepName = "model.Holes.AddThroughAll"
2568: hole18 = model.Holes.AddThroughAll(profile14, 1, holedata17)
            Case "S13b"
2570: stepName = "helpers.BasePlane"
2571: plane1 = BasePlane(doc, "XY")
2572: stepName = "doc.ProfileSets.Add"
2573: ps2 = doc.ProfileSets.Add()
2574: stepName = "ps2.Profiles.Add"
2575: profile3 = ps2.Profiles.Add(plane1)
2576: stepName = "profile3.Lines2d.AddBy2Points"
2577: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2578: stepName = "profile3.Lines2d.AddBy2Points"
2579: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2580: stepName = "profile3.Lines2d.AddBy2Points"
2581: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2582: stepName = "profile3.Lines2d.AddBy2Points"
2583: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2584: stepName = "profile3.Relations2d.AddKeypoint"
2585: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2586: stepName = "profile3.Relations2d.AddKeypoint"
2587: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2588: stepName = "profile3.Relations2d.AddKeypoint"
2589: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2590: stepName = "profile3.Relations2d.AddKeypoint"
2591: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2592: stepName = "profile3.Relations2d.AddFix"
2593: profile3.Relations2d.AddFix(line4)
2594: stepName = "profile3.Relations2d.AddFix"
2595: profile3.Relations2d.AddFix(line6)
2596: stepName = "profile3.Dimensions.Constraint"
2597: profile3.Dimensions.Constraint = False
2598: stepName = "profile3.Dimensions.AddLength"
2599: dimension8 = profile3.Dimensions.AddLength(line4)
2600: stepName = "profile3.Dimensions.AddLength"
2601: dimension9 = profile3.Dimensions.AddLength(line5)
2602: stepName = "profile3.End"
2603: validation10 = profile3.[End](8)
2604: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2605: stepName = "profile3.Visible"
2606: profile3.Visible = False
2607: stepName = "doc.SetGlobalParameter"
2608: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2609: stepName = "doc.SetGlobalParameter"
2610: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2611: stepName = "doc.SetGlobalParameter"
2612: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2613: stepName = "doc.Models.AddBaseTab"
2614: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2615: stepName = "helpers.FaceAt"
2616: face11 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
2617: stepName = "doc.RefPlanes.AddParallelByDistance"
2618: plane12 = doc.RefPlanes.AddParallelByDistance(face11, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2619: stepName = "doc.ProfileSets.Add"
2620: ps13 = doc.ProfileSets.Add()
2621: stepName = "ps13.Profiles.Add"
2622: profile14 = ps13.Profiles.Add(plane12)
2623: stepName = "profile14.Holes2d.Add"
2624: point15 = profile14.Holes2d.Add(Coordinate(profile14, 0.01, 0.01, 0.002, 0), Coordinate(profile14, 0.01, 0.01, 0.002, 1))
2625: stepName = "profile14.End"
2626: validation16 = profile14.[End](1)
2627: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
2628: stepName = "profile14.Visible"
2629: profile14.Visible = False
2630: stepName = "doc.HoleDataCollection.Add"
2631: holedata17 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2632: stepName = "model.Holes.AddThroughAll"
2633: hole18 = model.Holes.AddThroughAll(profile14, 1, holedata17)
2634: stepName = "helpers.BasePlane"
2635: plane19 = BasePlane(doc, "XY")
2636: stepName = "model.Patterns.AddByRectangular"
2637: array73 = TypedArray("Hole", New Object() {hole18})
2638: pattern20 = model.Patterns.AddByRectangular(1, array73, plane19, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
            Case "A01a"
2640: stepName = "helpers.Dependency"
2641: filename1 = Dependency("P01a")
2642: stepName = "doc.Occurrences.AddByFilename"
2643: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2644: stepName = "helpers.ClearInitialRelations"
2645: ClearInitialRelations(occurrence2)
2646: stepName = "occurrence2.PutTransform"
2647: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2648: stepName = "doc.Relations3d.AddGround"
2649: ground3 = doc.Relations3d.AddGround(occurrence2)
2650: stepName = "helpers.Dependency"
2651: filename4 = Dependency("P02a")
2652: stepName = "doc.Occurrences.AddByFilename"
2653: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2654: stepName = "helpers.ClearInitialRelations"
2655: ClearInitialRelations(occurrence5)
2656: stepName = "occurrence5.PutTransform"
2657: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
            Case "A01b"
2659: stepName = "helpers.Dependency"
2660: filename1 = Dependency("P01a")
2661: stepName = "doc.Occurrences.AddByFilename"
2662: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2663: stepName = "helpers.ClearInitialRelations"
2664: ClearInitialRelations(occurrence2)
2665: stepName = "occurrence2.PutTransform"
2666: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2667: stepName = "doc.Relations3d.AddGround"
2668: ground3 = doc.Relations3d.AddGround(occurrence2)
2669: stepName = "helpers.Dependency"
2670: filename4 = Dependency("P02a")
2671: stepName = "doc.Occurrences.AddByFilename"
2672: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2673: stepName = "helpers.ClearInitialRelations"
2674: ClearInitialRelations(occurrence5)
2675: stepName = "occurrence5.PutTransform"
2676: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
2677: stepName = "ground3.Delete"
2678: ground3.Delete()
            Case "A01c"
2680: stepName = "helpers.Dependency"
2681: filename1 = Dependency("P01a")
2682: stepName = "doc.Occurrences.AddByFilename"
2683: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2684: stepName = "helpers.ClearInitialRelations"
2685: ClearInitialRelations(occurrence2)
2686: stepName = "occurrence2.PutTransform"
2687: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2688: stepName = "doc.Relations3d.AddGround"
2689: ground3 = doc.Relations3d.AddGround(occurrence2)
2690: stepName = "helpers.Dependency"
2691: filename4 = Dependency("P02a")
2692: stepName = "doc.Occurrences.AddByFilename"
2693: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2694: stepName = "helpers.ClearInitialRelations"
2695: ClearInitialRelations(occurrence5)
2696: stepName = "occurrence5.PutTransform"
2697: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
2698: stepName = "doc.Relations3d.AddGround"
2699: ground6 = doc.Relations3d.AddGround(occurrence5)
            Case "A01d"
2701: stepName = "helpers.Dependency"
2702: filename1 = Dependency("P01a")
2703: stepName = "doc.Occurrences.AddByFilename"
2704: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2705: stepName = "helpers.ClearInitialRelations"
2706: ClearInitialRelations(occurrence2)
2707: stepName = "occurrence2.PutTransform"
2708: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2709: stepName = "doc.Relations3d.AddGround"
2710: ground3 = doc.Relations3d.AddGround(occurrence2)
2711: stepName = "helpers.Dependency"
2712: filename4 = Dependency("P02a")
2713: stepName = "doc.Occurrences.AddByFilename"
2714: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2715: stepName = "helpers.ClearInitialRelations"
2716: ClearInitialRelations(occurrence5)
2717: stepName = "occurrence5.PutTransform"
2718: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
2719: stepName = "occurrence5.Visible"
2720: occurrence5.Visible = False
            Case "A02a"
2722: stepName = "helpers.Dependency"
2723: filename1 = Dependency("P01a")
2724: stepName = "doc.Occurrences.AddByFilename"
2725: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2726: stepName = "helpers.ClearInitialRelations"
2727: ClearInitialRelations(occurrence2)
2728: stepName = "occurrence2.PutTransform"
2729: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2730: stepName = "doc.Relations3d.AddGround"
2731: ground3 = doc.Relations3d.AddGround(occurrence2)
2732: stepName = "helpers.Dependency"
2733: filename4 = Dependency("P02a")
2734: stepName = "doc.Occurrences.AddByFilename"
2735: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2736: stepName = "helpers.ClearInitialRelations"
2737: ClearInitialRelations(occurrence5)
2738: stepName = "occurrence5.PutTransform"
2739: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
2740: stepName = "occurrence5.OccurrenceDocument.Models.Item"
2741: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
2742: stepName = "helpers.FaceAt"
2743: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
2744: stepName = "doc.CreateReference"
2745: reference8 = doc.CreateReference(occurrence5, face7)
2746: stepName = "occurrence2.OccurrenceDocument.Models.Item"
2747: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
2748: stepName = "helpers.FaceAt"
2749: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
2750: stepName = "doc.CreateReference"
2751: reference11 = doc.CreateReference(occurrence2, face10)
2752: stepName = "doc.Relations3d.AddPlanar"
2753: array74 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
2754: array75 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
2755: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array74, array75)
2756: stepName = "relation12.FixedOffset"
2757: relation12.FixedOffset = True
2758: stepName = "relation12.Offset"
2759: relation12.Offset = 0.0
            Case "A02b"
2761: stepName = "helpers.Dependency"
2762: filename1 = Dependency("P01a")
2763: stepName = "doc.Occurrences.AddByFilename"
2764: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2765: stepName = "helpers.ClearInitialRelations"
2766: ClearInitialRelations(occurrence2)
2767: stepName = "occurrence2.PutTransform"
2768: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2769: stepName = "doc.Relations3d.AddGround"
2770: ground3 = doc.Relations3d.AddGround(occurrence2)
2771: stepName = "helpers.Dependency"
2772: filename4 = Dependency("P02a")
2773: stepName = "doc.Occurrences.AddByFilename"
2774: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2775: stepName = "helpers.ClearInitialRelations"
2776: ClearInitialRelations(occurrence5)
2777: stepName = "occurrence5.PutTransform"
2778: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
2779: stepName = "occurrence5.OccurrenceDocument.Models.Item"
2780: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
2781: stepName = "helpers.FaceAt"
2782: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
2783: stepName = "doc.CreateReference"
2784: reference8 = doc.CreateReference(occurrence5, face7)
2785: stepName = "occurrence2.OccurrenceDocument.Models.Item"
2786: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
2787: stepName = "helpers.FaceAt"
2788: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
2789: stepName = "doc.CreateReference"
2790: reference11 = doc.CreateReference(occurrence2, face10)
2791: stepName = "doc.Relations3d.AddPlanar"
2792: array76 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
2793: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
2794: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array76, array77)
2795: stepName = "relation12.FixedOffset"
2796: relation12.FixedOffset = True
2797: stepName = "relation12.Offset"
2798: relation12.Offset = 0.005
            Case "A03a"
2800: stepName = "helpers.Dependency"
2801: filename1 = Dependency("P01a")
2802: stepName = "doc.Occurrences.AddByFilename"
2803: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2804: stepName = "helpers.ClearInitialRelations"
2805: ClearInitialRelations(occurrence2)
2806: stepName = "occurrence2.PutTransform"
2807: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2808: stepName = "doc.Relations3d.AddGround"
2809: ground3 = doc.Relations3d.AddGround(occurrence2)
2810: stepName = "helpers.Dependency"
2811: filename4 = Dependency("P02a")
2812: stepName = "doc.Occurrences.AddByFilename"
2813: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2814: stepName = "helpers.ClearInitialRelations"
2815: ClearInitialRelations(occurrence5)
2816: stepName = "occurrence5.PutTransform"
2817: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
2818: stepName = "occurrence5.OccurrenceDocument.Models.Item"
2819: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
2820: stepName = "helpers.FaceAt"
2821: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
2822: stepName = "doc.CreateReference"
2823: reference8 = doc.CreateReference(occurrence5, face7)
2824: stepName = "occurrence2.OccurrenceDocument.Models.Item"
2825: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
2826: stepName = "helpers.FaceAt"
2827: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
2828: stepName = "doc.CreateReference"
2829: reference11 = doc.CreateReference(occurrence2, face10)
2830: stepName = "doc.Relations3d.AddPlanar"
2831: array78 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
2832: array79 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
2833: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array78, array79)
2834: stepName = "relation12.FixedOffset"
2835: relation12.FixedOffset = True
2836: stepName = "relation12.Offset"
2837: relation12.Offset = 0.0
            Case "A03b"
2839: stepName = "helpers.Dependency"
2840: filename1 = Dependency("P01a")
2841: stepName = "doc.Occurrences.AddByFilename"
2842: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2843: stepName = "helpers.ClearInitialRelations"
2844: ClearInitialRelations(occurrence2)
2845: stepName = "occurrence2.PutTransform"
2846: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2847: stepName = "doc.Relations3d.AddGround"
2848: ground3 = doc.Relations3d.AddGround(occurrence2)
2849: stepName = "helpers.Dependency"
2850: filename4 = Dependency("P02a")
2851: stepName = "doc.Occurrences.AddByFilename"
2852: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2853: stepName = "helpers.ClearInitialRelations"
2854: ClearInitialRelations(occurrence5)
2855: stepName = "occurrence5.PutTransform"
2856: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
2857: stepName = "occurrence5.OccurrenceDocument.Models.Item"
2858: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
2859: stepName = "helpers.FaceAt"
2860: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
2861: stepName = "doc.CreateReference"
2862: reference8 = doc.CreateReference(occurrence5, face7)
2863: stepName = "occurrence2.OccurrenceDocument.Models.Item"
2864: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
2865: stepName = "helpers.FaceAt"
2866: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
2867: stepName = "doc.CreateReference"
2868: reference11 = doc.CreateReference(occurrence2, face10)
2869: stepName = "doc.Relations3d.AddPlanar"
2870: array80 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
2871: array81 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
2872: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array80, array81)
2873: stepName = "relation12.FixedOffset"
2874: relation12.FixedOffset = True
2875: stepName = "relation12.Offset"
2876: relation12.Offset = 0.005
            Case "A04a"
2878: stepName = "helpers.Dependency"
2879: filename1 = Dependency("P01a")
2880: stepName = "doc.Occurrences.AddByFilename"
2881: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2882: stepName = "helpers.ClearInitialRelations"
2883: ClearInitialRelations(occurrence2)
2884: stepName = "occurrence2.PutTransform"
2885: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2886: stepName = "doc.Relations3d.AddGround"
2887: ground3 = doc.Relations3d.AddGround(occurrence2)
2888: stepName = "helpers.Dependency"
2889: filename4 = Dependency("P02a")
2890: stepName = "doc.Occurrences.AddByFilename"
2891: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2892: stepName = "helpers.ClearInitialRelations"
2893: ClearInitialRelations(occurrence5)
2894: stepName = "occurrence5.PutTransform"
2895: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
2896: stepName = "occurrence2.OccurrenceDocument.Models.Item"
2897: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
2898: stepName = "helpers.FaceAt"
2899: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
2900: stepName = "doc.CreateReference"
2901: reference8 = doc.CreateReference(occurrence2, face7)
2902: stepName = "occurrence5.OccurrenceDocument.Models.Item"
2903: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
2904: stepName = "helpers.FaceAt"
2905: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
2906: stepName = "doc.CreateReference"
2907: reference11 = doc.CreateReference(occurrence5, face10)
2908: stepName = "doc.Relations3d.AddAngular"
2909: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, reference8, reference11, 0.5235987755982988, True, True, True)
            Case "A04b"
2911: stepName = "helpers.Dependency"
2912: filename1 = Dependency("P01a")
2913: stepName = "doc.Occurrences.AddByFilename"
2914: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2915: stepName = "helpers.ClearInitialRelations"
2916: ClearInitialRelations(occurrence2)
2917: stepName = "occurrence2.PutTransform"
2918: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2919: stepName = "doc.Relations3d.AddGround"
2920: ground3 = doc.Relations3d.AddGround(occurrence2)
2921: stepName = "helpers.Dependency"
2922: filename4 = Dependency("P02a")
2923: stepName = "doc.Occurrences.AddByFilename"
2924: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2925: stepName = "helpers.ClearInitialRelations"
2926: ClearInitialRelations(occurrence5)
2927: stepName = "occurrence5.PutTransform"
2928: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
2929: stepName = "occurrence2.OccurrenceDocument.Models.Item"
2930: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
2931: stepName = "helpers.FaceAt"
2932: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
2933: stepName = "doc.CreateReference"
2934: reference8 = doc.CreateReference(occurrence2, face7)
2935: stepName = "occurrence5.OccurrenceDocument.Models.Item"
2936: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
2937: stepName = "helpers.FaceAt"
2938: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
2939: stepName = "doc.CreateReference"
2940: reference11 = doc.CreateReference(occurrence5, face10)
2941: stepName = "doc.Relations3d.AddAngular"
2942: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, reference8, reference11, 0.7853981633974483, True, True, True)
            Case "A07a"
2944: stepName = "helpers.Dependency"
2945: filename1 = Dependency("P01a")
2946: stepName = "doc.Occurrences.AddByFilename"
2947: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2948: stepName = "helpers.ClearInitialRelations"
2949: ClearInitialRelations(occurrence2)
2950: stepName = "occurrence2.PutTransform"
2951: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2952: stepName = "doc.Relations3d.AddGround"
2953: ground3 = doc.Relations3d.AddGround(occurrence2)
2954: stepName = "helpers.Dependency"
2955: filename4 = Dependency("P02a")
2956: stepName = "doc.Occurrences.AddByFilename"
2957: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2958: stepName = "helpers.ClearInitialRelations"
2959: ClearInitialRelations(occurrence5)
2960: stepName = "occurrence5.PutTransform"
2961: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
            Case "A07b"
2963: stepName = "helpers.Dependency"
2964: filename1 = Dependency("P01a")
2965: stepName = "doc.Occurrences.AddByFilename"
2966: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2967: stepName = "helpers.ClearInitialRelations"
2968: ClearInitialRelations(occurrence2)
2969: stepName = "occurrence2.PutTransform"
2970: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2971: stepName = "doc.Relations3d.AddGround"
2972: ground3 = doc.Relations3d.AddGround(occurrence2)
2973: stepName = "helpers.Dependency"
2974: filename4 = Dependency("P02a")
2975: stepName = "doc.Occurrences.AddByFilename"
2976: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2977: stepName = "helpers.ClearInitialRelations"
2978: ClearInitialRelations(occurrence5)
2979: stepName = "occurrence5.PutTransform"
2980: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
            Case Else
2982: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
2985: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
End Module
Public Class InteropSink
    Implements System.Runtime.InteropServices.ITypeLibImporterNotifySink
    Public Shared Cache As New Dictionary(Of String, System.Reflection.Assembly)()
    Public Sub ReportEvent(ByVal kind As System.Runtime.InteropServices.ImporterEventKind, ByVal code As Integer, ByVal message As String) Implements System.Runtime.InteropServices.ITypeLibImporterNotifySink.ReportEvent
    End Sub
    Public Function ResolveRef(ByVal library As Object) As System.Reflection.Assembly Implements System.Runtime.InteropServices.ITypeLibImporterNotifySink.ResolveRef
2996: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
2999: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
3000: If Cache.ContainsKey(name) Then Return Cache(name)
3001: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
3002: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
3004: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P12a","scripted":false,"why_not":"Solid Edge mapping not implemented for parameter; preserve requested expression history","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P12b","scripted":false,"why_not":"Solid Edge mapping not implemented for parameter; preserve requested expression history","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P14a","scripted":false,"why_not":"Solid Edge mapping not implemented for sketch3d; preserve requested application semantics","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P14b","scripted":false,"why_not":"Solid Edge mapping not implemented for sketch3d; preserve requested application semantics","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P15a","scripted":false,"why_not":"Solid Edge mapping not implemented for appearance; preserve requested application semantics","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P15b","scripted":false,"why_not":"Solid Edge mapping not implemented for appearance; preserve requested application semantics","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par"},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S02d","scripted":false,"why_not":"Sheet-metal flange height_datum alternative mapping is not implemented","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S02e","scripted":false,"why_not":"Sheet-metal flange bend_position alternative mapping is not implemented","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S02f","scripted":false,"why_not":"Sheet-metal flange option mapping is not implemented: from_corner, offset, width, width_type","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S02g","scripted":false,"why_not":"Sheet-metal flange option mapping is not implemented: offset1, offset2, width_type","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S02h","scripted":false,"why_not":"Sheet-metal flange option mapping is not implemented: bend_relief_depth","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S02i","scripted":false,"why_not":"Sheet-metal flange option mapping is not implemented: bend_transition","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S03a","scripted":false,"why_not":"Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S03b","scripted":false,"why_not":"Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S03c","scripted":false,"why_not":"Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S03d","scripted":false,"why_not":"Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S03e","scripted":false,"why_not":"Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S03f","scripted":false,"why_not":"Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S04a","scripted":false,"why_not":"Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S04b","scripted":false,"why_not":"Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S04c","scripted":false,"why_not":"Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S04d","scripted":false,"why_not":"Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S04e","scripted":false,"why_not":"Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S04f","scripted":false,"why_not":"Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S04g","scripted":false,"why_not":"Sheet-metal hem mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S05a","scripted":false,"why_not":"Sheet-metal multi-edge flange requires corner-gap and corner-relief mapping","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S06a","scripted":false,"why_not":"Sheet-metal flange option mapping is not implemented: bend_relief, bend_relief_width","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S06b","scripted":false,"why_not":"Sheet-metal flange option mapping is not implemented: bend_relief, bend_relief_width","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S06c","scripted":false,"why_not":"Sheet-metal flange option mapping is not implemented: bend_relief, bend_relief_width","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S06d","scripted":false,"why_not":"Sheet-metal flange option mapping is not implemented: bend_relief, bend_relief_width","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S07a","scripted":false,"why_not":"Sheet-metal corner_round mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S07b","scripted":false,"why_not":"Sheet-metal corner_round mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S07c","scripted":false,"why_not":"Sheet-metal corner_round mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S13c","scripted":false,"why_not":"Mixed feature mirror needs a proven common installed interface array; Hole and Pattern arrays cannot be combined as Object()","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"S13d","scripted":false,"why_not":"Sheet-metal flat_pattern mapping is not implemented; native ordered API and saved-state validation required","progid":"SolidEdge.SheetMetalDocument","suffix":".psm"},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A01e","scripted":false,"why_not":"Assembly suppression mapping is not implemented (Occurrence.Status is not a suppression setter)","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A05a","scripted":false,"why_not":"Assembly insert relationship mapping is not implemented; requires curved geometry references and Relations3d solver options","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A05b","scripted":false,"why_not":"Assembly insert relationship mapping is not implemented; requires curved geometry references and Relations3d solver options","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A06a","scripted":false,"why_not":"Assembly tangent relationship mapping is not implemented; requires curved geometry references and Relations3d solver options","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A06b","scripted":false,"why_not":"Assembly tangent relationship mapping is not implemented; requires curved geometry references and Relations3d solver options","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A08a","scripted":false,"why_not":"Solid Edge mapping not implemented for model_state; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A08b","scripted":false,"why_not":"Solid Edge mapping not implemented for model_state; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A09a","scripted":false,"why_not":"Solid Edge mapping not implemented for view_representation; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A09b","scripted":false,"why_not":"Solid Edge mapping not implemented for view_representation; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A10a","scripted":false,"why_not":"Solid Edge mapping not implemented for appearance; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm"},{"id":"A10b","scripted":false,"why_not":"Solid Edge mapping not implemented for appearance; preserve requested application semantics","progid":"SolidEdge.AssemblyDocument","suffix":".asm"}]
'@
[SolidEdgeFixtureBuilder]::Run($OutputFolder, $designs)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = [SolidEdgeFixtureBuilder]::RunFolder
[IO.Compression.ZipFile]::CreateFromDirectory($run, ($run + '.zip'), [IO.Compression.CompressionLevel]::Optimal, $true)
Write-Output ($run + '.zip')
