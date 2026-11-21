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
            CheckFeature(doc, result, 0, "add", "diagnose Models.AddLoftedProtrusion", True)
            LogMessage("Diagnostic loft succeeded; volume=" & CStr(result.Body.Volume))
        Finally
            Try
219: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            Finally
                app.DisplayAlerts = alerts
            End Try
        End Try
    End Sub

    Private Function BodyVolume(ByVal doc As Object) As Double
227: Dim total As Double = 0
        For i As Integer = 1 To doc.Models.Count
229: Dim volume As Double = CDbl(doc.Models.Item(i).Body.Volume)
230: If Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid body volume")
            total += volume
        Next
233: Return total
    End Function
    Private Sub CheckFeature(ByVal doc As Object, ByVal feature As Object, ByVal before As Double, ByVal effect As String, ByVal label As String, ByVal isModel As Boolean)
        ' Real Solid Edge 2026: reading Status (or a Model's Features) on a good feature can raise E_FAIL, and
        ' Status codes vary by feature type. The volume change is the dependable signal: a feature that leaves
        ' the body unchanged (or an additive one that does not add) is a silent failure.
239: If feature Is Nothing Then Throw New Exception(label & ": returned no feature")
240: Dim after As Double = BodyVolume(doc)
241: Dim tolerance As Double = Math.Max(0.000000000000001, Math.Abs(before) * 0.000000001)
242: If Math.Abs(after - before) <= tolerance OrElse (effect = "add" AndAlso after <= before + tolerance) Then Throw New Exception(label & ": feature changed nothing or did not add material; volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
243: If label = "model.Flanges.Add" Then
244: Dim low(2), high(2) As Double
            doc.Models.Item(1).Body.GetRange(low, high)
246: If (flangeDirection = "+Z" AndAlso high(2) <= flangeBeforeHigh(2) + 0.0000001) OrElse (flangeDirection = "-Z" AndAlso low(2) >= flangeBeforeLow(2) - 0.0000001) Then Throw New Exception(label & ": flange did not grow in requested direction " & flangeDirection)
        End If
    End Sub
    Private flangeBeforeLow(2), flangeBeforeHigh(2) As Double
    Private flangeDirection As String
    Private Function FlangeDiagnostic(ByVal model As Object, ByVal direction As String, ByVal edge As Object, ByVal side As Object, ByVal height As Double, ByVal radius As Double, ByVal neutral As Double, ByVal angle As Double) As Object
252: Dim start(2), finish(2) As Double
        flangeDirection = direction
        model.Body.GetRange(flangeBeforeLow, flangeBeforeHigh)
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        flangeDiagnosticText = "Flanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); args=[pLocatedEdge=chosen edge, FlangeSide=" & CStr(side) & ", FlangeLength(m)=" & CStr(height) & ", ThicknessSide=Missing, InsideRadius(m)=" & CStr(radius) & ", DimSide=Missing, BRType=Missing, BRWidth=Missing, BRLength=Missing, CRType=Missing, NeutralFactor=" & CStr(neutral) & ", BnParamType=Missing, BendAngle(rad)=" & CStr(angle) & ", FlangeType=igFlangeFullEdge]"
258: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
259: If method Is Nothing Then Throw New Exception("Installed Flanges.Add signature missing")
260: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
261: Dim expected As String() = {"pLocatedEdge", "FlangeSide", "FlangeLength", "ThicknessSide", "InsideRadius", "DimSide", "BRType", "BRWidth", "BRLength", "CRType", "NeutralFactor", "BnParamType", "BendAngle", "FlangeType"}
262: If parameters.Length < expected.Length Then Throw New Exception("Installed Flanges.Add signature too short")
        For i As Integer = 0 To expected.Length - 1
264: If parameters(i).Name <> expected(i) Then Throw New Exception("Installed Flanges.Add parameter " & CStr(i + 1) & " is " & parameters(i).Name & "; expected " & expected(i))
        Next
266: If parameters(1).ParameterType.Name <> "FeaturePropertyConstants" OrElse parameters(2).ParameterType IsNot GetType(Double) Then Throw New Exception("Installed Flanges.Add side/length types differ from audited signature")
267: If height <= 0 Then Throw New Exception("FlangeLength must be positive metres")
268: Return Nothing
    End Function
    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
272: If side = 3 Then Return side
273: Dim normal(2) As Double
274: plane.GetNormal(normal)
275: If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
276: Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
278: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
284: Dim u, v As Double
285: profile.Convert3DCoordinate(x, y, z, u, v)
286: Return If(index = 0, u, v)
        Catch ex As Exception
288: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
295: Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
296: Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
298: Dim candidate As Object = doc.RefPlanes.Item(i)
299: Dim normal(2), root(2) As Double
300: candidate.GetNormal(normal)
301: candidate.GetRootPoint(root)
302: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
304: If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
305: Return matches(0)
        Catch ex As Exception
307: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
313: If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
314: Return matches(0)
        Catch ex As Exception
316: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
322: Dim matches As New List(Of Object)()
323: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
325: Dim face As Object = faces.Item(i)
326: Dim low(2), high(2) As Double
327: Dim points() As Double = {x, y, z}
328: face.GetRange(low, high)
329: Dim inside As Boolean = True
            For k As Integer = 0 To 2
331: If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
333: If inside Then
334: Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
336: Dim flags(0) As Integer
337: Dim onFace(0) As Boolean
338: face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
339: face.GetNormal(1, parameters, normal)
340: face.GetPointAtParam(1, parameters, evaluated)
341: face.GetParamOnFace(1, parameters, onFace)
342: Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
343: If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
346: Return Unique(matches, "face")
        Catch ex As Exception
348: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
354: Dim matches As New List(Of Object)()
355: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
357: Dim edge As Object = edges.Item(i)
358: Dim low(2), high(2) As Double
359: Dim point() As Double = {x, y, z}
360: edge.GetRange(low, high)
361: Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
363: If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
364: If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
366: If fits Then matches.Add(edge)
        Next
368: Return Unique(matches, "straight edge")
        Catch ex As Exception
370: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
376: Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
378: Dim p(2) As Double
379: vertex.GetPointData(p)
380: If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
382: Return Unique(matches, "vertex")
        Catch ex As Exception
384: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
389: Dim matches As New List(Of Object)()
390: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
392: Dim face As Object = faces.Item(i)
393: Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
395: If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
401: Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
407: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
408: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
409: Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
410: Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
411: If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
412: Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
414: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
420: Dim low(2), high(2) As Double
421: face.GetRange(low, high)
422: Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
424: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
430: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
431: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
432: If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
434: If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
436: Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
438: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private Function Dependency(ByVal id As String) As String
        Try
445: Dim filename As String = Path.Combine(RunFolder, id & ".par")
446: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
447: Return filename
        Catch ex As Exception
449: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
457: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
460: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
468: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
472: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
474: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
478: Dim sets As Object = doc.Properties
479: Dim summary As Object = doc.SummaryInfo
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
494: If prop Is Nothing Then Continue For
                Try
496: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
497: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
                Catch ex As Exception
                    ' Read-only or unnamed entries are left as they are.
                End Try
            Next
        Next
    End Sub

    Public Sub Run(ByVal output As String, ByVal payload As String)
506: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
507: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
508: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
510: Dim rows As New List(Of Object)()
        Try
            app.DisplayAlerts = False
513: Dim version As String = CStr(app.Version)
514: Dim parts As String() = version.Split("."c)
515: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
516: Dim build As String = parts(2) & "." & parts(3)
517: Dim label As String = "SolidEdge-" & version & "-Build-" & build
            label = System.Text.RegularExpressions.Regex.Replace(label, "[^A-Za-z0-9_.-]", "-")
            RunFolder = Path.Combine(output, label)
520: If Directory.Exists(RunFolder) OrElse File.Exists(RunFolder & ".zip") Then Throw New Exception("Choose a fresh output folder")
            Directory.CreateDirectory(RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
523: Dim id As String = CStr(design("id"))
524: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
525: Dim nativeSuffix As String = CStr(design("suffix"))
526: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
527: Dim doc As Object = Nothing
                Try
529: If CBool(design("scripted")) Then
530: stepName = "Documents.Add"
531: doc = app.Documents.Add(CStr(design("progid")))
532: stepName = "ModelingMode"
533: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
534: stepName = "runtime interop"
                        InitializeInterop(app)
536: BuildDesign(doc, id)
537: stepName = "privacy/native"
538: BlankProperties(doc)
539: stepName = "SaveAs/native"
540: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
541: stepName = "privacy/STEP"
542: BlankProperties(doc)
543: stepName = "SaveAs/STEP"
544: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
546: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
547: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
555: Dim location As Integer = Erl()
556: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
557: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                    row("status") = "failed"
                    row("error") = errorText
                Finally
562: If doc IsNot Nothing Then
                        Try
564: stepName = "Close"
565: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
567: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
573: If CStr(row("status")) = "failed" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
579: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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

    Private flangeDiagnosticText As String = ""
    Private Sub BuildDesign(ByVal doc As Object, ByVal id As String)
598: Dim arc6, axis12, axisline11, chamfer14, chamfer15, chamfer16, circle14, circle15, circle4, circle5, componentmodel6, componentmodel9, diagnostic13, dimension15, dimension16, dimension21, dimension22, dimension5, dimension6, dimension7, dimension8, dimension9, edge12, edge13, edge14, face10, face12, face13, face14, face15, face7, face9, feature12, feature14, feature18, feature19, feature24, feature8, feature9, filename1, filename4, flange14, ground3, ground6, hole16, hole19, hole20, holedata15, holedata18, holedata19, line17, line18, line19, line20, line4, line5, line6, line7, line8, mirror26, model, occurrence2, occurrence5, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane18, plane2, plane21, plane22, plane27, point13, point16, point17, profile12, profile13, profile14, profile15, profile16, profile3, profile4, ps11, ps12, ps13, ps14, ps15, ps2, ps3, reference11, reference8, relation12, round14, round15, round16, thinwall13, validation10, validation14, validation16, validation17, validation18, validation23, validation6, validation7, vertex14, vertex15, volume11, volume13, volume15, volume16, volume17, volume18, volume20, volume21, volume23, volume24, volume25, volume28, volume7, volume8 As Object
599: Dim array1, array10, array11, array12, array13, array14, array15, array16, array17, array18, array19, array2, array20, array21, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array9 As Array
        Try
        flangeDiagnosticText = ""
        Select Case id
            Case "P01a"
604: stepName = "helpers.BasePlane"
605: plane1 = BasePlane(doc, "XY")
606: stepName = "doc.ProfileSets.Add"
607: ps2 = doc.ProfileSets.Add()
608: stepName = "ps2.Profiles.Add"
609: profile3 = ps2.Profiles.Add(plane1)
610: stepName = "profile3.Lines2d.AddBy2Points"
611: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
612: stepName = "profile3.Lines2d.AddBy2Points"
613: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
614: stepName = "profile3.Lines2d.AddBy2Points"
615: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
616: stepName = "profile3.Lines2d.AddBy2Points"
617: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
618: stepName = "profile3.Relations2d.AddKeypoint"
619: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
620: stepName = "profile3.Relations2d.AddKeypoint"
621: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
622: stepName = "profile3.Relations2d.AddKeypoint"
623: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
624: stepName = "profile3.Relations2d.AddKeypoint"
625: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
626: stepName = "profile3.Relations2d.AddFix"
627: profile3.Relations2d.AddFix(line4)
628: stepName = "profile3.Relations2d.AddFix"
629: profile3.Relations2d.AddFix(line6)
630: stepName = "profile3.Dimensions.Constraint"
631: profile3.Dimensions.Constraint = False
632: stepName = "profile3.Dimensions.AddLength"
633: dimension8 = profile3.Dimensions.AddLength(line4)
634: stepName = "profile3.Dimensions.AddLength"
635: dimension9 = profile3.Dimensions.AddLength(line5)
636: stepName = "profile3.End"
637: validation10 = profile3.[End](8)
638: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
639: stepName = "profile3.Visible"
640: profile3.Visible = False
641: stepName = "helpers.BodyVolume"
642: volume11 = BodyVolume(doc)
643: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
644: array1 = TypedArray("Profile", New Object() {profile3})
645: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
646: stepName = "helpers.CheckFeature"
647: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
648: stepName = "model.ExtrudedProtrusions.Item"
649: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
651: stepName = "helpers.BasePlane"
652: plane1 = BasePlane(doc, "XY")
653: stepName = "doc.ProfileSets.Add"
654: ps2 = doc.ProfileSets.Add()
655: stepName = "ps2.Profiles.Add"
656: profile3 = ps2.Profiles.Add(plane1)
657: stepName = "profile3.Lines2d.AddBy2Points"
658: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
659: stepName = "profile3.Lines2d.AddBy2Points"
660: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
661: stepName = "profile3.Lines2d.AddBy2Points"
662: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
663: stepName = "profile3.Lines2d.AddBy2Points"
664: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
665: stepName = "profile3.Relations2d.AddKeypoint"
666: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
667: stepName = "profile3.Relations2d.AddKeypoint"
668: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
669: stepName = "profile3.Relations2d.AddKeypoint"
670: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
671: stepName = "profile3.Relations2d.AddKeypoint"
672: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
673: stepName = "profile3.Relations2d.AddFix"
674: profile3.Relations2d.AddFix(line4)
675: stepName = "profile3.Relations2d.AddFix"
676: profile3.Relations2d.AddFix(line6)
677: stepName = "profile3.Dimensions.Constraint"
678: profile3.Dimensions.Constraint = False
679: stepName = "profile3.Dimensions.AddLength"
680: dimension8 = profile3.Dimensions.AddLength(line4)
681: stepName = "profile3.Dimensions.AddLength"
682: dimension9 = profile3.Dimensions.AddLength(line5)
683: stepName = "profile3.End"
684: validation10 = profile3.[End](8)
685: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
686: stepName = "profile3.Visible"
687: profile3.Visible = False
688: stepName = "helpers.BodyVolume"
689: volume11 = BodyVolume(doc)
690: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
691: array2 = TypedArray("Profile", New Object() {profile3})
692: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
693: stepName = "helpers.CheckFeature"
694: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
695: stepName = "model.ExtrudedProtrusions.Item"
696: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
698: stepName = "helpers.BasePlane"
699: plane1 = BasePlane(doc, "XZ")
700: stepName = "doc.ProfileSets.Add"
701: ps2 = doc.ProfileSets.Add()
702: stepName = "ps2.Profiles.Add"
703: profile3 = ps2.Profiles.Add(plane1)
704: stepName = "profile3.Lines2d.AddBy2Points"
705: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
706: stepName = "profile3.Lines2d.AddBy2Points"
707: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
708: stepName = "profile3.Lines2d.AddBy2Points"
709: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
710: stepName = "profile3.Lines2d.AddBy2Points"
711: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
712: stepName = "profile3.Relations2d.AddKeypoint"
713: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
714: stepName = "profile3.Relations2d.AddKeypoint"
715: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
716: stepName = "profile3.Relations2d.AddKeypoint"
717: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
718: stepName = "profile3.Relations2d.AddKeypoint"
719: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
720: stepName = "profile3.Relations2d.AddFix"
721: profile3.Relations2d.AddFix(line4)
722: stepName = "profile3.Relations2d.AddFix"
723: profile3.Relations2d.AddFix(line6)
724: stepName = "profile3.Dimensions.Constraint"
725: profile3.Dimensions.Constraint = False
726: stepName = "profile3.Dimensions.AddLength"
727: dimension8 = profile3.Dimensions.AddLength(line4)
728: stepName = "profile3.Dimensions.AddLength"
729: dimension9 = profile3.Dimensions.AddLength(line5)
730: stepName = "profile3.End"
731: validation10 = profile3.[End](8)
732: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
733: stepName = "profile3.Visible"
734: profile3.Visible = False
735: stepName = "profile3.Lines2d.AddBy2Points"
736: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
737: stepName = "profile3.SetAxisOfRevolution"
738: axis12 = profile3.SetAxisOfRevolution(axisline11)
739: stepName = "helpers.BodyVolume"
740: volume13 = BodyVolume(doc)
741: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
742: array3 = TypedArray("Profile", New Object() {profile3})
743: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
744: stepName = "helpers.CheckFeature"
745: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
746: stepName = "model.RevolvedProtrusions.Item"
747: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
749: stepName = "helpers.BasePlane"
750: plane1 = BasePlane(doc, "XZ")
751: stepName = "doc.ProfileSets.Add"
752: ps2 = doc.ProfileSets.Add()
753: stepName = "ps2.Profiles.Add"
754: profile3 = ps2.Profiles.Add(plane1)
755: stepName = "profile3.Lines2d.AddBy2Points"
756: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
757: stepName = "profile3.Lines2d.AddBy2Points"
758: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
759: stepName = "profile3.Lines2d.AddBy2Points"
760: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
761: stepName = "profile3.Lines2d.AddBy2Points"
762: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
763: stepName = "profile3.Relations2d.AddKeypoint"
764: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
765: stepName = "profile3.Relations2d.AddKeypoint"
766: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
767: stepName = "profile3.Relations2d.AddKeypoint"
768: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
769: stepName = "profile3.Relations2d.AddKeypoint"
770: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
771: stepName = "profile3.Relations2d.AddFix"
772: profile3.Relations2d.AddFix(line4)
773: stepName = "profile3.Relations2d.AddFix"
774: profile3.Relations2d.AddFix(line6)
775: stepName = "profile3.Dimensions.Constraint"
776: profile3.Dimensions.Constraint = False
777: stepName = "profile3.Dimensions.AddLength"
778: dimension8 = profile3.Dimensions.AddLength(line4)
779: stepName = "profile3.Dimensions.AddLength"
780: dimension9 = profile3.Dimensions.AddLength(line5)
781: stepName = "profile3.End"
782: validation10 = profile3.[End](8)
783: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
784: stepName = "profile3.Visible"
785: profile3.Visible = False
786: stepName = "profile3.Lines2d.AddBy2Points"
787: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
788: stepName = "profile3.SetAxisOfRevolution"
789: axis12 = profile3.SetAxisOfRevolution(axisline11)
790: stepName = "helpers.BodyVolume"
791: volume13 = BodyVolume(doc)
792: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
793: array4 = TypedArray("Profile", New Object() {profile3})
794: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
795: stepName = "helpers.CheckFeature"
796: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
797: stepName = "model.RevolvedProtrusions.Item"
798: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
800: stepName = "helpers.BasePlane"
801: plane1 = BasePlane(doc, "XY")
802: stepName = "doc.ProfileSets.Add"
803: ps2 = doc.ProfileSets.Add()
804: stepName = "ps2.Profiles.Add"
805: profile3 = ps2.Profiles.Add(plane1)
806: stepName = "profile3.Lines2d.AddBy2Points"
807: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
808: stepName = "profile3.Lines2d.AddBy2Points"
809: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
810: stepName = "profile3.Lines2d.AddBy2Points"
811: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
812: stepName = "profile3.Lines2d.AddBy2Points"
813: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
814: stepName = "profile3.Relations2d.AddKeypoint"
815: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
816: stepName = "profile3.Relations2d.AddKeypoint"
817: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
818: stepName = "profile3.Relations2d.AddKeypoint"
819: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
820: stepName = "profile3.Relations2d.AddKeypoint"
821: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
822: stepName = "profile3.Relations2d.AddFix"
823: profile3.Relations2d.AddFix(line4)
824: stepName = "profile3.Relations2d.AddFix"
825: profile3.Relations2d.AddFix(line6)
826: stepName = "profile3.Dimensions.Constraint"
827: profile3.Dimensions.Constraint = False
828: stepName = "profile3.Dimensions.AddLength"
829: dimension8 = profile3.Dimensions.AddLength(line4)
830: stepName = "profile3.Dimensions.AddLength"
831: dimension9 = profile3.Dimensions.AddLength(line5)
832: stepName = "profile3.End"
833: validation10 = profile3.[End](8)
834: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
835: stepName = "profile3.Visible"
836: profile3.Visible = False
837: stepName = "helpers.BodyVolume"
838: volume11 = BodyVolume(doc)
839: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
840: array5 = TypedArray("Profile", New Object() {profile3})
841: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
842: stepName = "helpers.CheckFeature"
843: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
844: stepName = "model.ExtrudedProtrusions.Item"
845: feature12 = model.ExtrudedProtrusions.Item(1)
846: stepName = "helpers.FaceAt"
847: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
848: stepName = "doc.RefPlanes.AddParallelByDistance"
849: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
850: stepName = "doc.ProfileSets.Add"
851: ps15 = doc.ProfileSets.Add()
852: stepName = "ps15.Profiles.Add"
853: profile16 = ps15.Profiles.Add(plane14)
854: stepName = "profile16.Holes2d.Add"
855: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
856: stepName = "profile16.End"
857: validation18 = profile16.[End](1)
858: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
859: stepName = "profile16.Visible"
860: profile16.Visible = False
861: stepName = "doc.HoleDataCollection.Add"
862: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
863: stepName = "helpers.BodyVolume"
864: volume21 = BodyVolume(doc)
865: stepName = "model.Holes.AddThroughAll"
866: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
867: stepName = "helpers.CheckFeature"
868: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
870: stepName = "helpers.BasePlane"
871: plane1 = BasePlane(doc, "XY")
872: stepName = "doc.ProfileSets.Add"
873: ps2 = doc.ProfileSets.Add()
874: stepName = "ps2.Profiles.Add"
875: profile3 = ps2.Profiles.Add(plane1)
876: stepName = "profile3.Lines2d.AddBy2Points"
877: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
878: stepName = "profile3.Lines2d.AddBy2Points"
879: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
880: stepName = "profile3.Lines2d.AddBy2Points"
881: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
882: stepName = "profile3.Lines2d.AddBy2Points"
883: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
884: stepName = "profile3.Relations2d.AddKeypoint"
885: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
886: stepName = "profile3.Relations2d.AddKeypoint"
887: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
888: stepName = "profile3.Relations2d.AddKeypoint"
889: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
890: stepName = "profile3.Relations2d.AddKeypoint"
891: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
892: stepName = "profile3.Relations2d.AddFix"
893: profile3.Relations2d.AddFix(line4)
894: stepName = "profile3.Relations2d.AddFix"
895: profile3.Relations2d.AddFix(line6)
896: stepName = "profile3.Dimensions.Constraint"
897: profile3.Dimensions.Constraint = False
898: stepName = "profile3.Dimensions.AddLength"
899: dimension8 = profile3.Dimensions.AddLength(line4)
900: stepName = "profile3.Dimensions.AddLength"
901: dimension9 = profile3.Dimensions.AddLength(line5)
902: stepName = "profile3.End"
903: validation10 = profile3.[End](8)
904: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
905: stepName = "profile3.Visible"
906: profile3.Visible = False
907: stepName = "helpers.BodyVolume"
908: volume11 = BodyVolume(doc)
909: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
910: array6 = TypedArray("Profile", New Object() {profile3})
911: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
912: stepName = "helpers.CheckFeature"
913: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
914: stepName = "model.ExtrudedProtrusions.Item"
915: feature12 = model.ExtrudedProtrusions.Item(1)
916: stepName = "helpers.FaceAt"
917: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
918: stepName = "doc.RefPlanes.AddParallelByDistance"
919: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
920: stepName = "doc.ProfileSets.Add"
921: ps15 = doc.ProfileSets.Add()
922: stepName = "ps15.Profiles.Add"
923: profile16 = ps15.Profiles.Add(plane14)
924: stepName = "profile16.Holes2d.Add"
925: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
926: stepName = "profile16.End"
927: validation18 = profile16.[End](1)
928: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
929: stepName = "profile16.Visible"
930: profile16.Visible = False
931: stepName = "doc.HoleDataCollection.Add"
932: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
933: stepName = "helpers.BodyVolume"
934: volume21 = BodyVolume(doc)
935: stepName = "model.Holes.AddThroughAll"
936: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
937: stepName = "helpers.CheckFeature"
938: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
940: stepName = "helpers.BasePlane"
941: plane1 = BasePlane(doc, "XY")
942: stepName = "doc.ProfileSets.Add"
943: ps2 = doc.ProfileSets.Add()
944: stepName = "ps2.Profiles.Add"
945: profile3 = ps2.Profiles.Add(plane1)
946: stepName = "profile3.Lines2d.AddBy2Points"
947: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
948: stepName = "profile3.Lines2d.AddBy2Points"
949: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
950: stepName = "profile3.Lines2d.AddBy2Points"
951: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
952: stepName = "profile3.Lines2d.AddBy2Points"
953: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
954: stepName = "profile3.Relations2d.AddKeypoint"
955: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
956: stepName = "profile3.Relations2d.AddKeypoint"
957: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
958: stepName = "profile3.Relations2d.AddKeypoint"
959: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
960: stepName = "profile3.Relations2d.AddKeypoint"
961: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
962: stepName = "profile3.Relations2d.AddFix"
963: profile3.Relations2d.AddFix(line4)
964: stepName = "profile3.Relations2d.AddFix"
965: profile3.Relations2d.AddFix(line6)
966: stepName = "profile3.Dimensions.Constraint"
967: profile3.Dimensions.Constraint = False
968: stepName = "profile3.Dimensions.AddLength"
969: dimension8 = profile3.Dimensions.AddLength(line4)
970: stepName = "profile3.Dimensions.AddLength"
971: dimension9 = profile3.Dimensions.AddLength(line5)
972: stepName = "profile3.End"
973: validation10 = profile3.[End](8)
974: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
975: stepName = "profile3.Visible"
976: profile3.Visible = False
977: stepName = "helpers.BodyVolume"
978: volume11 = BodyVolume(doc)
979: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
980: array7 = TypedArray("Profile", New Object() {profile3})
981: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
982: stepName = "helpers.CheckFeature"
983: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
984: stepName = "model.ExtrudedProtrusions.Item"
985: feature12 = model.ExtrudedProtrusions.Item(1)
986: stepName = "helpers.EdgeAt"
987: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
988: stepName = "helpers.BodyVolume"
989: volume15 = BodyVolume(doc)
990: stepName = "model.Rounds.Add"
991: array8 = TypedArray("Edge", New Object() {edge13})
992: array9 = TypedArray("Double", New Object() {0.002})
993: round14 = model.Rounds.Add(1, array8, array9)
994: stepName = "helpers.CheckFeature"
995: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
997: stepName = "helpers.BasePlane"
998: plane1 = BasePlane(doc, "XY")
999: stepName = "doc.ProfileSets.Add"
1000: ps2 = doc.ProfileSets.Add()
1001: stepName = "ps2.Profiles.Add"
1002: profile3 = ps2.Profiles.Add(plane1)
1003: stepName = "profile3.Lines2d.AddBy2Points"
1004: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1005: stepName = "profile3.Lines2d.AddBy2Points"
1006: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1007: stepName = "profile3.Lines2d.AddBy2Points"
1008: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1009: stepName = "profile3.Lines2d.AddBy2Points"
1010: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1011: stepName = "profile3.Relations2d.AddKeypoint"
1012: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1013: stepName = "profile3.Relations2d.AddKeypoint"
1014: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1015: stepName = "profile3.Relations2d.AddKeypoint"
1016: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1017: stepName = "profile3.Relations2d.AddKeypoint"
1018: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1019: stepName = "profile3.Relations2d.AddFix"
1020: profile3.Relations2d.AddFix(line4)
1021: stepName = "profile3.Relations2d.AddFix"
1022: profile3.Relations2d.AddFix(line6)
1023: stepName = "profile3.Dimensions.Constraint"
1024: profile3.Dimensions.Constraint = False
1025: stepName = "profile3.Dimensions.AddLength"
1026: dimension8 = profile3.Dimensions.AddLength(line4)
1027: stepName = "profile3.Dimensions.AddLength"
1028: dimension9 = profile3.Dimensions.AddLength(line5)
1029: stepName = "profile3.End"
1030: validation10 = profile3.[End](8)
1031: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1032: stepName = "profile3.Visible"
1033: profile3.Visible = False
1034: stepName = "helpers.BodyVolume"
1035: volume11 = BodyVolume(doc)
1036: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1037: array10 = TypedArray("Profile", New Object() {profile3})
1038: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
1039: stepName = "helpers.CheckFeature"
1040: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1041: stepName = "model.ExtrudedProtrusions.Item"
1042: feature12 = model.ExtrudedProtrusions.Item(1)
1043: stepName = "helpers.EdgeAt"
1044: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1045: stepName = "helpers.BodyVolume"
1046: volume15 = BodyVolume(doc)
1047: stepName = "model.Rounds.Add"
1048: array11 = TypedArray("Edge", New Object() {edge13})
1049: array12 = TypedArray("Double", New Object() {0.003})
1050: round14 = model.Rounds.Add(1, array11, array12)
1051: stepName = "helpers.CheckFeature"
1052: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
1054: stepName = "helpers.BasePlane"
1055: plane1 = BasePlane(doc, "XY")
1056: stepName = "doc.ProfileSets.Add"
1057: ps2 = doc.ProfileSets.Add()
1058: stepName = "ps2.Profiles.Add"
1059: profile3 = ps2.Profiles.Add(plane1)
1060: stepName = "profile3.Lines2d.AddBy2Points"
1061: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1062: stepName = "profile3.Lines2d.AddBy2Points"
1063: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1064: stepName = "profile3.Lines2d.AddBy2Points"
1065: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1066: stepName = "profile3.Lines2d.AddBy2Points"
1067: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1068: stepName = "profile3.Relations2d.AddKeypoint"
1069: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1070: stepName = "profile3.Relations2d.AddKeypoint"
1071: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1072: stepName = "profile3.Relations2d.AddKeypoint"
1073: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1074: stepName = "profile3.Relations2d.AddKeypoint"
1075: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1076: stepName = "profile3.Relations2d.AddFix"
1077: profile3.Relations2d.AddFix(line4)
1078: stepName = "profile3.Relations2d.AddFix"
1079: profile3.Relations2d.AddFix(line6)
1080: stepName = "profile3.Dimensions.Constraint"
1081: profile3.Dimensions.Constraint = False
1082: stepName = "profile3.Dimensions.AddLength"
1083: dimension8 = profile3.Dimensions.AddLength(line4)
1084: stepName = "profile3.Dimensions.AddLength"
1085: dimension9 = profile3.Dimensions.AddLength(line5)
1086: stepName = "profile3.End"
1087: validation10 = profile3.[End](8)
1088: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1089: stepName = "profile3.Visible"
1090: profile3.Visible = False
1091: stepName = "helpers.BodyVolume"
1092: volume11 = BodyVolume(doc)
1093: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1094: array13 = TypedArray("Profile", New Object() {profile3})
1095: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
1096: stepName = "helpers.CheckFeature"
1097: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1098: stepName = "model.ExtrudedProtrusions.Item"
1099: feature12 = model.ExtrudedProtrusions.Item(1)
1100: stepName = "helpers.EdgeAt"
1101: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1102: stepName = "helpers.EdgeAt"
1103: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
1104: stepName = "helpers.BodyVolume"
1105: volume16 = BodyVolume(doc)
1106: stepName = "model.Rounds.Add"
1107: array14 = TypedArray("Edge", New Object() {edge13, edge14})
1108: array15 = TypedArray("Double", New Object() {0.002, 0.002})
1109: round15 = model.Rounds.Add(2, array14, array15)
1110: stepName = "helpers.CheckFeature"
1111: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
1113: stepName = "helpers.BasePlane"
1114: plane1 = BasePlane(doc, "XY")
1115: stepName = "doc.ProfileSets.Add"
1116: ps2 = doc.ProfileSets.Add()
1117: stepName = "ps2.Profiles.Add"
1118: profile3 = ps2.Profiles.Add(plane1)
1119: stepName = "profile3.Lines2d.AddBy2Points"
1120: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1121: stepName = "profile3.Lines2d.AddBy2Points"
1122: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1123: stepName = "profile3.Lines2d.AddBy2Points"
1124: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1125: stepName = "profile3.Lines2d.AddBy2Points"
1126: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1127: stepName = "profile3.Relations2d.AddKeypoint"
1128: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1129: stepName = "profile3.Relations2d.AddKeypoint"
1130: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1131: stepName = "profile3.Relations2d.AddKeypoint"
1132: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1133: stepName = "profile3.Relations2d.AddKeypoint"
1134: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1135: stepName = "profile3.Relations2d.AddFix"
1136: profile3.Relations2d.AddFix(line4)
1137: stepName = "profile3.Relations2d.AddFix"
1138: profile3.Relations2d.AddFix(line6)
1139: stepName = "profile3.Dimensions.Constraint"
1140: profile3.Dimensions.Constraint = False
1141: stepName = "profile3.Dimensions.AddLength"
1142: dimension8 = profile3.Dimensions.AddLength(line4)
1143: stepName = "profile3.Dimensions.AddLength"
1144: dimension9 = profile3.Dimensions.AddLength(line5)
1145: stepName = "profile3.End"
1146: validation10 = profile3.[End](8)
1147: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1148: stepName = "profile3.Visible"
1149: profile3.Visible = False
1150: stepName = "helpers.BodyVolume"
1151: volume11 = BodyVolume(doc)
1152: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1153: array16 = TypedArray("Profile", New Object() {profile3})
1154: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
1155: stepName = "helpers.CheckFeature"
1156: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1157: stepName = "model.ExtrudedProtrusions.Item"
1158: feature12 = model.ExtrudedProtrusions.Item(1)
1159: stepName = "helpers.EdgeAt"
1160: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1161: stepName = "helpers.VertexAt"
1162: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
1163: stepName = "helpers.VertexAt"
1164: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
1165: stepName = "helpers.BodyVolume"
1166: volume17 = BodyVolume(doc)
1167: stepName = "model.Rounds.AddVariable"
1168: array17 = TypedArray("Edge", New Object() {edge13})
1169: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
1170: array19 = TypedArray("Double", New Object() {0.001, 0.003})
1171: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
1172: stepName = "helpers.CheckFeature"
1173: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
1175: stepName = "helpers.BasePlane"
1176: plane1 = BasePlane(doc, "XY")
1177: stepName = "doc.ProfileSets.Add"
1178: ps2 = doc.ProfileSets.Add()
1179: stepName = "ps2.Profiles.Add"
1180: profile3 = ps2.Profiles.Add(plane1)
1181: stepName = "profile3.Lines2d.AddBy2Points"
1182: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1183: stepName = "profile3.Lines2d.AddBy2Points"
1184: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1185: stepName = "profile3.Lines2d.AddBy2Points"
1186: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1187: stepName = "profile3.Lines2d.AddBy2Points"
1188: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1189: stepName = "profile3.Relations2d.AddKeypoint"
1190: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1191: stepName = "profile3.Relations2d.AddKeypoint"
1192: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1193: stepName = "profile3.Relations2d.AddKeypoint"
1194: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1195: stepName = "profile3.Relations2d.AddKeypoint"
1196: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1197: stepName = "profile3.Relations2d.AddFix"
1198: profile3.Relations2d.AddFix(line4)
1199: stepName = "profile3.Relations2d.AddFix"
1200: profile3.Relations2d.AddFix(line6)
1201: stepName = "profile3.Dimensions.Constraint"
1202: profile3.Dimensions.Constraint = False
1203: stepName = "profile3.Dimensions.AddLength"
1204: dimension8 = profile3.Dimensions.AddLength(line4)
1205: stepName = "profile3.Dimensions.AddLength"
1206: dimension9 = profile3.Dimensions.AddLength(line5)
1207: stepName = "profile3.End"
1208: validation10 = profile3.[End](8)
1209: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1210: stepName = "profile3.Visible"
1211: profile3.Visible = False
1212: stepName = "helpers.BodyVolume"
1213: volume11 = BodyVolume(doc)
1214: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1215: array20 = TypedArray("Profile", New Object() {profile3})
1216: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
1217: stepName = "helpers.CheckFeature"
1218: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1219: stepName = "model.ExtrudedProtrusions.Item"
1220: feature12 = model.ExtrudedProtrusions.Item(1)
1221: stepName = "helpers.EdgeAt"
1222: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1223: stepName = "helpers.VertexAt"
1224: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
1225: stepName = "helpers.VertexAt"
1226: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
1227: stepName = "helpers.BodyVolume"
1228: volume17 = BodyVolume(doc)
1229: stepName = "model.Rounds.AddVariable"
1230: array21 = TypedArray("Edge", New Object() {edge13})
1231: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
1232: array23 = TypedArray("Double", New Object() {0.003, 0.001})
1233: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
1234: stepName = "helpers.CheckFeature"
1235: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
1237: stepName = "helpers.BasePlane"
1238: plane1 = BasePlane(doc, "XY")
1239: stepName = "doc.ProfileSets.Add"
1240: ps2 = doc.ProfileSets.Add()
1241: stepName = "ps2.Profiles.Add"
1242: profile3 = ps2.Profiles.Add(plane1)
1243: stepName = "profile3.Lines2d.AddBy2Points"
1244: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1245: stepName = "profile3.Lines2d.AddBy2Points"
1246: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1247: stepName = "profile3.Lines2d.AddBy2Points"
1248: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1249: stepName = "profile3.Lines2d.AddBy2Points"
1250: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1251: stepName = "profile3.Relations2d.AddKeypoint"
1252: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1253: stepName = "profile3.Relations2d.AddKeypoint"
1254: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1255: stepName = "profile3.Relations2d.AddKeypoint"
1256: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1257: stepName = "profile3.Relations2d.AddKeypoint"
1258: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1259: stepName = "profile3.Relations2d.AddFix"
1260: profile3.Relations2d.AddFix(line4)
1261: stepName = "profile3.Relations2d.AddFix"
1262: profile3.Relations2d.AddFix(line6)
1263: stepName = "profile3.Dimensions.Constraint"
1264: profile3.Dimensions.Constraint = False
1265: stepName = "profile3.Dimensions.AddLength"
1266: dimension8 = profile3.Dimensions.AddLength(line4)
1267: stepName = "profile3.Dimensions.AddLength"
1268: dimension9 = profile3.Dimensions.AddLength(line5)
1269: stepName = "profile3.End"
1270: validation10 = profile3.[End](8)
1271: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1272: stepName = "profile3.Visible"
1273: profile3.Visible = False
1274: stepName = "helpers.BodyVolume"
1275: volume11 = BodyVolume(doc)
1276: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1277: array24 = TypedArray("Profile", New Object() {profile3})
1278: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
1279: stepName = "helpers.CheckFeature"
1280: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1281: stepName = "model.ExtrudedProtrusions.Item"
1282: feature12 = model.ExtrudedProtrusions.Item(1)
1283: stepName = "helpers.EdgeAt"
1284: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1285: stepName = "helpers.BodyVolume"
1286: volume15 = BodyVolume(doc)
1287: stepName = "model.Chamfers.AddEqualSetback"
1288: array25 = TypedArray("Edge", New Object() {edge13})
1289: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
1290: stepName = "helpers.CheckFeature"
1291: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
1293: stepName = "helpers.BasePlane"
1294: plane1 = BasePlane(doc, "XY")
1295: stepName = "doc.ProfileSets.Add"
1296: ps2 = doc.ProfileSets.Add()
1297: stepName = "ps2.Profiles.Add"
1298: profile3 = ps2.Profiles.Add(plane1)
1299: stepName = "profile3.Lines2d.AddBy2Points"
1300: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1301: stepName = "profile3.Lines2d.AddBy2Points"
1302: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1303: stepName = "profile3.Lines2d.AddBy2Points"
1304: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1305: stepName = "profile3.Lines2d.AddBy2Points"
1306: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1307: stepName = "profile3.Relations2d.AddKeypoint"
1308: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1309: stepName = "profile3.Relations2d.AddKeypoint"
1310: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1311: stepName = "profile3.Relations2d.AddKeypoint"
1312: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1313: stepName = "profile3.Relations2d.AddKeypoint"
1314: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1315: stepName = "profile3.Relations2d.AddFix"
1316: profile3.Relations2d.AddFix(line4)
1317: stepName = "profile3.Relations2d.AddFix"
1318: profile3.Relations2d.AddFix(line6)
1319: stepName = "profile3.Dimensions.Constraint"
1320: profile3.Dimensions.Constraint = False
1321: stepName = "profile3.Dimensions.AddLength"
1322: dimension8 = profile3.Dimensions.AddLength(line4)
1323: stepName = "profile3.Dimensions.AddLength"
1324: dimension9 = profile3.Dimensions.AddLength(line5)
1325: stepName = "profile3.End"
1326: validation10 = profile3.[End](8)
1327: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1328: stepName = "profile3.Visible"
1329: profile3.Visible = False
1330: stepName = "helpers.BodyVolume"
1331: volume11 = BodyVolume(doc)
1332: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1333: array26 = TypedArray("Profile", New Object() {profile3})
1334: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
1335: stepName = "helpers.CheckFeature"
1336: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1337: stepName = "model.ExtrudedProtrusions.Item"
1338: feature12 = model.ExtrudedProtrusions.Item(1)
1339: stepName = "helpers.EdgeAt"
1340: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1341: stepName = "helpers.BodyVolume"
1342: volume15 = BodyVolume(doc)
1343: stepName = "model.Chamfers.AddEqualSetback"
1344: array27 = TypedArray("Edge", New Object() {edge13})
1345: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
1346: stepName = "helpers.CheckFeature"
1347: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
1349: stepName = "helpers.BasePlane"
1350: plane1 = BasePlane(doc, "XY")
1351: stepName = "doc.ProfileSets.Add"
1352: ps2 = doc.ProfileSets.Add()
1353: stepName = "ps2.Profiles.Add"
1354: profile3 = ps2.Profiles.Add(plane1)
1355: stepName = "profile3.Lines2d.AddBy2Points"
1356: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1357: stepName = "profile3.Lines2d.AddBy2Points"
1358: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1359: stepName = "profile3.Lines2d.AddBy2Points"
1360: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1361: stepName = "profile3.Lines2d.AddBy2Points"
1362: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1363: stepName = "profile3.Relations2d.AddKeypoint"
1364: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1365: stepName = "profile3.Relations2d.AddKeypoint"
1366: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1367: stepName = "profile3.Relations2d.AddKeypoint"
1368: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1369: stepName = "profile3.Relations2d.AddKeypoint"
1370: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1371: stepName = "profile3.Relations2d.AddFix"
1372: profile3.Relations2d.AddFix(line4)
1373: stepName = "profile3.Relations2d.AddFix"
1374: profile3.Relations2d.AddFix(line6)
1375: stepName = "profile3.Dimensions.Constraint"
1376: profile3.Dimensions.Constraint = False
1377: stepName = "profile3.Dimensions.AddLength"
1378: dimension8 = profile3.Dimensions.AddLength(line4)
1379: stepName = "profile3.Dimensions.AddLength"
1380: dimension9 = profile3.Dimensions.AddLength(line5)
1381: stepName = "profile3.End"
1382: validation10 = profile3.[End](8)
1383: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1384: stepName = "profile3.Visible"
1385: profile3.Visible = False
1386: stepName = "helpers.BodyVolume"
1387: volume11 = BodyVolume(doc)
1388: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1389: array28 = TypedArray("Profile", New Object() {profile3})
1390: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
1391: stepName = "helpers.CheckFeature"
1392: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1393: stepName = "model.ExtrudedProtrusions.Item"
1394: feature12 = model.ExtrudedProtrusions.Item(1)
1395: stepName = "helpers.EdgeAt"
1396: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1397: stepName = "helpers.ChamferFace"
1398: face14 = ChamferFace(model, edge13, False)
1399: stepName = "helpers.BodyVolume"
1400: volume16 = BodyVolume(doc)
1401: stepName = "model.Chamfers.AddUnequalSetback"
1402: array29 = TypedArray("Edge", New Object() {edge13})
1403: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
1404: stepName = "helpers.CheckFeature"
1405: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
1407: stepName = "helpers.BasePlane"
1408: plane1 = BasePlane(doc, "XY")
1409: stepName = "doc.ProfileSets.Add"
1410: ps2 = doc.ProfileSets.Add()
1411: stepName = "ps2.Profiles.Add"
1412: profile3 = ps2.Profiles.Add(plane1)
1413: stepName = "profile3.Lines2d.AddBy2Points"
1414: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1415: stepName = "profile3.Lines2d.AddBy2Points"
1416: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1417: stepName = "profile3.Lines2d.AddBy2Points"
1418: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1419: stepName = "profile3.Lines2d.AddBy2Points"
1420: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1421: stepName = "profile3.Relations2d.AddKeypoint"
1422: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1423: stepName = "profile3.Relations2d.AddKeypoint"
1424: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1425: stepName = "profile3.Relations2d.AddKeypoint"
1426: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1427: stepName = "profile3.Relations2d.AddKeypoint"
1428: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1429: stepName = "profile3.Relations2d.AddFix"
1430: profile3.Relations2d.AddFix(line4)
1431: stepName = "profile3.Relations2d.AddFix"
1432: profile3.Relations2d.AddFix(line6)
1433: stepName = "profile3.Dimensions.Constraint"
1434: profile3.Dimensions.Constraint = False
1435: stepName = "profile3.Dimensions.AddLength"
1436: dimension8 = profile3.Dimensions.AddLength(line4)
1437: stepName = "profile3.Dimensions.AddLength"
1438: dimension9 = profile3.Dimensions.AddLength(line5)
1439: stepName = "profile3.End"
1440: validation10 = profile3.[End](8)
1441: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1442: stepName = "profile3.Visible"
1443: profile3.Visible = False
1444: stepName = "helpers.BodyVolume"
1445: volume11 = BodyVolume(doc)
1446: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1447: array30 = TypedArray("Profile", New Object() {profile3})
1448: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
1449: stepName = "helpers.CheckFeature"
1450: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1451: stepName = "model.ExtrudedProtrusions.Item"
1452: feature12 = model.ExtrudedProtrusions.Item(1)
1453: stepName = "helpers.EdgeAt"
1454: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1455: stepName = "helpers.ChamferFace"
1456: face14 = ChamferFace(model, edge13, True)
1457: stepName = "helpers.BodyVolume"
1458: volume16 = BodyVolume(doc)
1459: stepName = "model.Chamfers.AddUnequalSetback"
1460: array31 = TypedArray("Edge", New Object() {edge13})
1461: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
1462: stepName = "helpers.CheckFeature"
1463: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
1465: stepName = "helpers.BasePlane"
1466: plane1 = BasePlane(doc, "XY")
1467: stepName = "doc.ProfileSets.Add"
1468: ps2 = doc.ProfileSets.Add()
1469: stepName = "ps2.Profiles.Add"
1470: profile3 = ps2.Profiles.Add(plane1)
1471: stepName = "profile3.Lines2d.AddBy2Points"
1472: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1473: stepName = "profile3.Lines2d.AddBy2Points"
1474: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1475: stepName = "profile3.Lines2d.AddBy2Points"
1476: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1477: stepName = "profile3.Lines2d.AddBy2Points"
1478: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1479: stepName = "profile3.Relations2d.AddKeypoint"
1480: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1481: stepName = "profile3.Relations2d.AddKeypoint"
1482: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1483: stepName = "profile3.Relations2d.AddKeypoint"
1484: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1485: stepName = "profile3.Relations2d.AddKeypoint"
1486: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1487: stepName = "profile3.Relations2d.AddFix"
1488: profile3.Relations2d.AddFix(line4)
1489: stepName = "profile3.Relations2d.AddFix"
1490: profile3.Relations2d.AddFix(line6)
1491: stepName = "profile3.Dimensions.Constraint"
1492: profile3.Dimensions.Constraint = False
1493: stepName = "profile3.Dimensions.AddLength"
1494: dimension8 = profile3.Dimensions.AddLength(line4)
1495: stepName = "profile3.Dimensions.AddLength"
1496: dimension9 = profile3.Dimensions.AddLength(line5)
1497: stepName = "profile3.End"
1498: validation10 = profile3.[End](8)
1499: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1500: stepName = "profile3.Visible"
1501: profile3.Visible = False
1502: stepName = "helpers.BodyVolume"
1503: volume11 = BodyVolume(doc)
1504: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1505: array32 = TypedArray("Profile", New Object() {profile3})
1506: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
1507: stepName = "helpers.CheckFeature"
1508: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1509: stepName = "model.ExtrudedProtrusions.Item"
1510: feature12 = model.ExtrudedProtrusions.Item(1)
1511: stepName = "helpers.EdgeAt"
1512: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1513: stepName = "helpers.FaceAt"
1514: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1515: stepName = "helpers.BodyVolume"
1516: volume16 = BodyVolume(doc)
1517: stepName = "model.Chamfers.AddSetbackAngle"
1518: array33 = TypedArray("Edge", New Object() {edge13})
1519: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
1520: stepName = "helpers.CheckFeature"
1521: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
1523: stepName = "helpers.BasePlane"
1524: plane1 = BasePlane(doc, "XY")
1525: stepName = "doc.ProfileSets.Add"
1526: ps2 = doc.ProfileSets.Add()
1527: stepName = "ps2.Profiles.Add"
1528: profile3 = ps2.Profiles.Add(plane1)
1529: stepName = "profile3.Lines2d.AddBy2Points"
1530: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1531: stepName = "profile3.Lines2d.AddBy2Points"
1532: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1533: stepName = "profile3.Lines2d.AddBy2Points"
1534: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1535: stepName = "profile3.Lines2d.AddBy2Points"
1536: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1537: stepName = "profile3.Relations2d.AddKeypoint"
1538: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1539: stepName = "profile3.Relations2d.AddKeypoint"
1540: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1541: stepName = "profile3.Relations2d.AddKeypoint"
1542: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1543: stepName = "profile3.Relations2d.AddKeypoint"
1544: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1545: stepName = "profile3.Relations2d.AddFix"
1546: profile3.Relations2d.AddFix(line4)
1547: stepName = "profile3.Relations2d.AddFix"
1548: profile3.Relations2d.AddFix(line6)
1549: stepName = "profile3.Dimensions.Constraint"
1550: profile3.Dimensions.Constraint = False
1551: stepName = "profile3.Dimensions.AddLength"
1552: dimension8 = profile3.Dimensions.AddLength(line4)
1553: stepName = "profile3.Dimensions.AddLength"
1554: dimension9 = profile3.Dimensions.AddLength(line5)
1555: stepName = "profile3.End"
1556: validation10 = profile3.[End](8)
1557: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1558: stepName = "profile3.Visible"
1559: profile3.Visible = False
1560: stepName = "helpers.BodyVolume"
1561: volume11 = BodyVolume(doc)
1562: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1563: array34 = TypedArray("Profile", New Object() {profile3})
1564: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
1565: stepName = "helpers.CheckFeature"
1566: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1567: stepName = "model.ExtrudedProtrusions.Item"
1568: feature12 = model.ExtrudedProtrusions.Item(1)
1569: stepName = "helpers.EdgeAt"
1570: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
1571: stepName = "helpers.FaceAt"
1572: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1573: stepName = "helpers.OtherFace"
1574: face15 = OtherFace(model, edge13, face14)
1575: stepName = "helpers.BodyVolume"
1576: volume17 = BodyVolume(doc)
1577: stepName = "model.Chamfers.AddSetbackAngle"
1578: array35 = TypedArray("Edge", New Object() {edge13})
1579: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
1580: stepName = "helpers.CheckFeature"
1581: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
1583: stepName = "helpers.BasePlane"
1584: plane1 = BasePlane(doc, "XY")
1585: stepName = "doc.ProfileSets.Add"
1586: ps2 = doc.ProfileSets.Add()
1587: stepName = "ps2.Profiles.Add"
1588: profile3 = ps2.Profiles.Add(plane1)
1589: stepName = "profile3.Lines2d.AddBy2Points"
1590: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1591: stepName = "profile3.Lines2d.AddBy2Points"
1592: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1593: stepName = "profile3.Lines2d.AddBy2Points"
1594: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1595: stepName = "profile3.Lines2d.AddBy2Points"
1596: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1597: stepName = "profile3.Relations2d.AddKeypoint"
1598: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1599: stepName = "profile3.Relations2d.AddKeypoint"
1600: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1601: stepName = "profile3.Relations2d.AddKeypoint"
1602: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1603: stepName = "profile3.Relations2d.AddKeypoint"
1604: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1605: stepName = "profile3.Relations2d.AddFix"
1606: profile3.Relations2d.AddFix(line4)
1607: stepName = "profile3.Relations2d.AddFix"
1608: profile3.Relations2d.AddFix(line6)
1609: stepName = "profile3.Dimensions.Constraint"
1610: profile3.Dimensions.Constraint = False
1611: stepName = "profile3.Dimensions.AddLength"
1612: dimension8 = profile3.Dimensions.AddLength(line4)
1613: stepName = "profile3.Dimensions.AddLength"
1614: dimension9 = profile3.Dimensions.AddLength(line5)
1615: stepName = "profile3.End"
1616: validation10 = profile3.[End](8)
1617: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1618: stepName = "profile3.Visible"
1619: profile3.Visible = False
1620: stepName = "helpers.BodyVolume"
1621: volume11 = BodyVolume(doc)
1622: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1623: array36 = TypedArray("Profile", New Object() {profile3})
1624: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
1625: stepName = "helpers.CheckFeature"
1626: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1627: stepName = "model.ExtrudedProtrusions.Item"
1628: feature12 = model.ExtrudedProtrusions.Item(1)
1629: stepName = "helpers.FaceAt"
1630: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1631: stepName = "helpers.BodyVolume"
1632: volume15 = BodyVolume(doc)
1633: stepName = "model.Thinwalls.Add"
1634: array37 = TypedArray("Face", New Object() {face14})
1635: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
1636: stepName = "helpers.CheckFeature"
1637: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
1639: stepName = "helpers.BasePlane"
1640: plane1 = BasePlane(doc, "XY")
1641: stepName = "doc.ProfileSets.Add"
1642: ps2 = doc.ProfileSets.Add()
1643: stepName = "ps2.Profiles.Add"
1644: profile3 = ps2.Profiles.Add(plane1)
1645: stepName = "profile3.Lines2d.AddBy2Points"
1646: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1647: stepName = "profile3.Lines2d.AddBy2Points"
1648: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1649: stepName = "profile3.Lines2d.AddBy2Points"
1650: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1651: stepName = "profile3.Lines2d.AddBy2Points"
1652: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1653: stepName = "profile3.Relations2d.AddKeypoint"
1654: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1655: stepName = "profile3.Relations2d.AddKeypoint"
1656: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1657: stepName = "profile3.Relations2d.AddKeypoint"
1658: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1659: stepName = "profile3.Relations2d.AddKeypoint"
1660: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1661: stepName = "profile3.Relations2d.AddFix"
1662: profile3.Relations2d.AddFix(line4)
1663: stepName = "profile3.Relations2d.AddFix"
1664: profile3.Relations2d.AddFix(line6)
1665: stepName = "profile3.Dimensions.Constraint"
1666: profile3.Dimensions.Constraint = False
1667: stepName = "profile3.Dimensions.AddLength"
1668: dimension8 = profile3.Dimensions.AddLength(line4)
1669: stepName = "profile3.Dimensions.AddLength"
1670: dimension9 = profile3.Dimensions.AddLength(line5)
1671: stepName = "profile3.End"
1672: validation10 = profile3.[End](8)
1673: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1674: stepName = "profile3.Visible"
1675: profile3.Visible = False
1676: stepName = "helpers.BodyVolume"
1677: volume11 = BodyVolume(doc)
1678: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1679: array38 = TypedArray("Profile", New Object() {profile3})
1680: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
1681: stepName = "helpers.CheckFeature"
1682: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1683: stepName = "model.ExtrudedProtrusions.Item"
1684: feature12 = model.ExtrudedProtrusions.Item(1)
1685: stepName = "helpers.FaceAt"
1686: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1687: stepName = "helpers.BodyVolume"
1688: volume15 = BodyVolume(doc)
1689: stepName = "model.Thinwalls.Add"
1690: array39 = TypedArray("Face", New Object() {face14})
1691: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
1692: stepName = "helpers.CheckFeature"
1693: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
1695: stepName = "helpers.BasePlane"
1696: plane1 = BasePlane(doc, "XY")
1697: stepName = "doc.ProfileSets.Add"
1698: ps2 = doc.ProfileSets.Add()
1699: stepName = "ps2.Profiles.Add"
1700: profile3 = ps2.Profiles.Add(plane1)
1701: stepName = "profile3.Lines2d.AddBy2Points"
1702: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
1703: stepName = "profile3.Lines2d.AddBy2Points"
1704: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
1705: stepName = "profile3.Lines2d.AddBy2Points"
1706: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
1707: stepName = "profile3.Lines2d.AddBy2Points"
1708: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
1709: stepName = "profile3.Relations2d.AddKeypoint"
1710: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1711: stepName = "profile3.Relations2d.AddKeypoint"
1712: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1713: stepName = "profile3.Relations2d.AddKeypoint"
1714: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1715: stepName = "profile3.Relations2d.AddKeypoint"
1716: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1717: stepName = "profile3.Relations2d.AddFix"
1718: profile3.Relations2d.AddFix(line4)
1719: stepName = "profile3.Relations2d.AddFix"
1720: profile3.Relations2d.AddFix(line6)
1721: stepName = "profile3.Dimensions.Constraint"
1722: profile3.Dimensions.Constraint = False
1723: stepName = "profile3.Dimensions.AddLength"
1724: dimension8 = profile3.Dimensions.AddLength(line4)
1725: stepName = "profile3.Dimensions.AddLength"
1726: dimension9 = profile3.Dimensions.AddLength(line5)
1727: stepName = "profile3.End"
1728: validation10 = profile3.[End](8)
1729: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1730: stepName = "profile3.Visible"
1731: profile3.Visible = False
1732: stepName = "helpers.BodyVolume"
1733: volume11 = BodyVolume(doc)
1734: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1735: array40 = TypedArray("Profile", New Object() {profile3})
1736: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
1737: stepName = "helpers.CheckFeature"
1738: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1739: stepName = "model.ExtrudedProtrusions.Item"
1740: feature12 = model.ExtrudedProtrusions.Item(1)
1741: stepName = "helpers.FaceAt"
1742: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
1743: stepName = "doc.RefPlanes.AddParallelByDistance"
1744: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1745: stepName = "doc.ProfileSets.Add"
1746: ps15 = doc.ProfileSets.Add()
1747: stepName = "ps15.Profiles.Add"
1748: profile16 = ps15.Profiles.Add(plane14)
1749: stepName = "profile16.Holes2d.Add"
1750: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
1751: stepName = "profile16.End"
1752: validation18 = profile16.[End](1)
1753: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1754: stepName = "profile16.Visible"
1755: profile16.Visible = False
1756: stepName = "doc.HoleDataCollection.Add"
1757: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
1758: stepName = "helpers.BodyVolume"
1759: volume21 = BodyVolume(doc)
1760: stepName = "model.Holes.AddThroughAll"
1761: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1762: stepName = "helpers.CheckFeature"
1763: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
1764: stepName = "helpers.BasePlane"
1765: plane22 = BasePlane(doc, "XY")
1766: stepName = "helpers.BodyVolume"
1767: volume24 = BodyVolume(doc)
1768: stepName = "model.Patterns.AddByRectangular"
1769: array41 = TypedArray("Hole", New Object() {hole20})
1770: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
1771: stepName = "helpers.CheckFeature"
1772: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
1774: stepName = "helpers.BasePlane"
1775: plane1 = BasePlane(doc, "XY")
1776: stepName = "doc.ProfileSets.Add"
1777: ps2 = doc.ProfileSets.Add()
1778: stepName = "ps2.Profiles.Add"
1779: profile3 = ps2.Profiles.Add(plane1)
1780: stepName = "profile3.Lines2d.AddBy2Points"
1781: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
1782: stepName = "profile3.Lines2d.AddBy2Points"
1783: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
1784: stepName = "profile3.Lines2d.AddBy2Points"
1785: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
1786: stepName = "profile3.Lines2d.AddBy2Points"
1787: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
1788: stepName = "profile3.Relations2d.AddKeypoint"
1789: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1790: stepName = "profile3.Relations2d.AddKeypoint"
1791: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1792: stepName = "profile3.Relations2d.AddKeypoint"
1793: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1794: stepName = "profile3.Relations2d.AddKeypoint"
1795: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1796: stepName = "profile3.Relations2d.AddFix"
1797: profile3.Relations2d.AddFix(line4)
1798: stepName = "profile3.Relations2d.AddFix"
1799: profile3.Relations2d.AddFix(line6)
1800: stepName = "profile3.Dimensions.Constraint"
1801: profile3.Dimensions.Constraint = False
1802: stepName = "profile3.Dimensions.AddLength"
1803: dimension8 = profile3.Dimensions.AddLength(line4)
1804: stepName = "profile3.Dimensions.AddLength"
1805: dimension9 = profile3.Dimensions.AddLength(line5)
1806: stepName = "profile3.End"
1807: validation10 = profile3.[End](8)
1808: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1809: stepName = "profile3.Visible"
1810: profile3.Visible = False
1811: stepName = "helpers.BodyVolume"
1812: volume11 = BodyVolume(doc)
1813: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1814: array42 = TypedArray("Profile", New Object() {profile3})
1815: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
1816: stepName = "helpers.CheckFeature"
1817: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1818: stepName = "model.ExtrudedProtrusions.Item"
1819: feature12 = model.ExtrudedProtrusions.Item(1)
1820: stepName = "helpers.FaceAt"
1821: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
1822: stepName = "doc.RefPlanes.AddParallelByDistance"
1823: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1824: stepName = "doc.ProfileSets.Add"
1825: ps15 = doc.ProfileSets.Add()
1826: stepName = "ps15.Profiles.Add"
1827: profile16 = ps15.Profiles.Add(plane14)
1828: stepName = "profile16.Holes2d.Add"
1829: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
1830: stepName = "profile16.End"
1831: validation18 = profile16.[End](1)
1832: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1833: stepName = "profile16.Visible"
1834: profile16.Visible = False
1835: stepName = "doc.HoleDataCollection.Add"
1836: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
1837: stepName = "helpers.BodyVolume"
1838: volume21 = BodyVolume(doc)
1839: stepName = "model.Holes.AddThroughAll"
1840: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1841: stepName = "helpers.CheckFeature"
1842: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
1843: stepName = "helpers.BasePlane"
1844: plane22 = BasePlane(doc, "XY")
1845: stepName = "helpers.BodyVolume"
1846: volume24 = BodyVolume(doc)
1847: stepName = "model.Patterns.AddByRectangular"
1848: array43 = TypedArray("Hole", New Object() {hole20})
1849: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
1850: stepName = "helpers.CheckFeature"
1851: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
1853: stepName = "helpers.BasePlane"
1854: plane1 = BasePlane(doc, "XY")
1855: stepName = "doc.ProfileSets.Add"
1856: ps2 = doc.ProfileSets.Add()
1857: stepName = "ps2.Profiles.Add"
1858: profile3 = ps2.Profiles.Add(plane1)
1859: stepName = "profile3.Circles2d.AddByCenterRadius"
1860: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
1861: stepName = "profile3.Relations2d.AddFix"
1862: profile3.Relations2d.AddFix(circle4)
1863: stepName = "profile3.Dimensions.Constraint"
1864: profile3.Dimensions.Constraint = False
1865: stepName = "profile3.Dimensions.AddCircularDiameter"
1866: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
1867: stepName = "profile3.End"
1868: validation6 = profile3.[End](8)
1869: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
1870: stepName = "profile3.Visible"
1871: profile3.Visible = False
1872: stepName = "helpers.BodyVolume"
1873: volume7 = BodyVolume(doc)
1874: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1875: array44 = TypedArray("Profile", New Object() {profile3})
1876: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
1877: stepName = "helpers.CheckFeature"
1878: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1879: stepName = "model.ExtrudedProtrusions.Item"
1880: feature8 = model.ExtrudedProtrusions.Item(1)
1881: stepName = "helpers.FaceAt"
1882: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
1883: stepName = "doc.RefPlanes.AddParallelByDistance"
1884: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1885: stepName = "doc.ProfileSets.Add"
1886: ps11 = doc.ProfileSets.Add()
1887: stepName = "ps11.Profiles.Add"
1888: profile12 = ps11.Profiles.Add(plane10)
1889: stepName = "profile12.Holes2d.Add"
1890: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
1891: stepName = "profile12.End"
1892: validation14 = profile12.[End](1)
1893: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
1894: stepName = "profile12.Visible"
1895: profile12.Visible = False
1896: stepName = "doc.HoleDataCollection.Add"
1897: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
1898: stepName = "helpers.BodyVolume"
1899: volume17 = BodyVolume(doc)
1900: stepName = "model.Holes.AddThroughAll"
1901: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
1902: stepName = "helpers.CheckFeature"
1903: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
1904: stepName = "helpers.BasePlane"
1905: plane18 = BasePlane(doc, "XY")
1906: stepName = "helpers.BodyVolume"
1907: volume20 = BodyVolume(doc)
1908: stepName = "model.Patterns.AddByCircular"
1909: array45 = TypedArray("Hole", New Object() {hole16})
1910: array46 = TypedArray("Double", New Object() {0, 0, 0})
1911: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
1912: stepName = "helpers.CheckFeature"
1913: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
1915: stepName = "helpers.BasePlane"
1916: plane1 = BasePlane(doc, "XY")
1917: stepName = "doc.ProfileSets.Add"
1918: ps2 = doc.ProfileSets.Add()
1919: stepName = "ps2.Profiles.Add"
1920: profile3 = ps2.Profiles.Add(plane1)
1921: stepName = "profile3.Circles2d.AddByCenterRadius"
1922: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
1923: stepName = "profile3.Relations2d.AddFix"
1924: profile3.Relations2d.AddFix(circle4)
1925: stepName = "profile3.Dimensions.Constraint"
1926: profile3.Dimensions.Constraint = False
1927: stepName = "profile3.Dimensions.AddCircularDiameter"
1928: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
1929: stepName = "profile3.End"
1930: validation6 = profile3.[End](8)
1931: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
1932: stepName = "profile3.Visible"
1933: profile3.Visible = False
1934: stepName = "helpers.BodyVolume"
1935: volume7 = BodyVolume(doc)
1936: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1937: array47 = TypedArray("Profile", New Object() {profile3})
1938: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
1939: stepName = "helpers.CheckFeature"
1940: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1941: stepName = "model.ExtrudedProtrusions.Item"
1942: feature8 = model.ExtrudedProtrusions.Item(1)
1943: stepName = "helpers.FaceAt"
1944: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
1945: stepName = "doc.RefPlanes.AddParallelByDistance"
1946: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1947: stepName = "doc.ProfileSets.Add"
1948: ps11 = doc.ProfileSets.Add()
1949: stepName = "ps11.Profiles.Add"
1950: profile12 = ps11.Profiles.Add(plane10)
1951: stepName = "profile12.Holes2d.Add"
1952: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
1953: stepName = "profile12.End"
1954: validation14 = profile12.[End](1)
1955: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
1956: stepName = "profile12.Visible"
1957: profile12.Visible = False
1958: stepName = "doc.HoleDataCollection.Add"
1959: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
1960: stepName = "helpers.BodyVolume"
1961: volume17 = BodyVolume(doc)
1962: stepName = "model.Holes.AddThroughAll"
1963: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
1964: stepName = "helpers.CheckFeature"
1965: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
1966: stepName = "helpers.BasePlane"
1967: plane18 = BasePlane(doc, "XY")
1968: stepName = "helpers.BodyVolume"
1969: volume20 = BodyVolume(doc)
1970: stepName = "model.Patterns.AddByCircular"
1971: array48 = TypedArray("Hole", New Object() {hole16})
1972: array49 = TypedArray("Double", New Object() {0, 0, 0})
1973: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
1974: stepName = "helpers.CheckFeature"
1975: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
1977: stepName = "helpers.BasePlane"
1978: plane1 = BasePlane(doc, "XY")
1979: stepName = "doc.ProfileSets.Add"
1980: ps2 = doc.ProfileSets.Add()
1981: stepName = "ps2.Profiles.Add"
1982: profile3 = ps2.Profiles.Add(plane1)
1983: stepName = "profile3.Lines2d.AddBy2Points"
1984: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1985: stepName = "profile3.Lines2d.AddBy2Points"
1986: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1987: stepName = "profile3.Lines2d.AddBy2Points"
1988: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1989: stepName = "profile3.Lines2d.AddBy2Points"
1990: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1991: stepName = "profile3.Relations2d.AddKeypoint"
1992: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1993: stepName = "profile3.Relations2d.AddKeypoint"
1994: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1995: stepName = "profile3.Relations2d.AddKeypoint"
1996: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1997: stepName = "profile3.Relations2d.AddKeypoint"
1998: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1999: stepName = "profile3.Relations2d.AddFix"
2000: profile3.Relations2d.AddFix(line4)
2001: stepName = "profile3.Relations2d.AddFix"
2002: profile3.Relations2d.AddFix(line6)
2003: stepName = "profile3.Dimensions.Constraint"
2004: profile3.Dimensions.Constraint = False
2005: stepName = "profile3.Dimensions.AddLength"
2006: dimension8 = profile3.Dimensions.AddLength(line4)
2007: stepName = "profile3.Dimensions.AddLength"
2008: dimension9 = profile3.Dimensions.AddLength(line5)
2009: stepName = "profile3.End"
2010: validation10 = profile3.[End](8)
2011: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2012: stepName = "profile3.Visible"
2013: profile3.Visible = False
2014: stepName = "helpers.BodyVolume"
2015: volume11 = BodyVolume(doc)
2016: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2017: array50 = TypedArray("Profile", New Object() {profile3})
2018: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
2019: stepName = "helpers.CheckFeature"
2020: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2021: stepName = "model.ExtrudedProtrusions.Item"
2022: feature12 = model.ExtrudedProtrusions.Item(1)
2023: stepName = "helpers.FaceAt"
2024: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2025: stepName = "doc.RefPlanes.AddParallelByDistance"
2026: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2027: stepName = "doc.ProfileSets.Add"
2028: ps15 = doc.ProfileSets.Add()
2029: stepName = "ps15.Profiles.Add"
2030: profile16 = ps15.Profiles.Add(plane14)
2031: stepName = "profile16.Lines2d.AddBy2Points"
2032: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
2033: stepName = "profile16.Lines2d.AddBy2Points"
2034: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
2035: stepName = "profile16.Lines2d.AddBy2Points"
2036: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
2037: stepName = "profile16.Lines2d.AddBy2Points"
2038: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
2039: stepName = "profile16.Relations2d.AddKeypoint"
2040: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2041: stepName = "profile16.Relations2d.AddKeypoint"
2042: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2043: stepName = "profile16.Relations2d.AddKeypoint"
2044: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2045: stepName = "profile16.Relations2d.AddKeypoint"
2046: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2047: stepName = "profile16.Relations2d.AddFix"
2048: profile16.Relations2d.AddFix(line17)
2049: stepName = "profile16.Relations2d.AddFix"
2050: profile16.Relations2d.AddFix(line19)
2051: stepName = "profile16.Dimensions.Constraint"
2052: profile16.Dimensions.Constraint = False
2053: stepName = "profile16.Dimensions.AddLength"
2054: dimension21 = profile16.Dimensions.AddLength(line17)
2055: stepName = "profile16.Dimensions.AddLength"
2056: dimension22 = profile16.Dimensions.AddLength(line18)
2057: stepName = "profile16.End"
2058: validation23 = profile16.[End](1)
2059: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2060: stepName = "profile16.Visible"
2061: profile16.Visible = False
2062: stepName = "helpers.BodyVolume"
2063: volume25 = BodyVolume(doc)
2064: stepName = "model.ExtrudedProtrusions.AddFinite"
2065: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2066: stepName = "helpers.CheckFeature"
2067: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2068: stepName = "helpers.BasePlane"
2069: plane27 = BasePlane(doc, "XZ")
2070: stepName = "helpers.BodyVolume"
2071: volume28 = BodyVolume(doc)
2072: stepName = "model.MirrorCopies.Add"
2073: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2074: mirror26 = model.MirrorCopies.Add(plane27, 1, array51)
2075: stepName = "helpers.CheckFeature"
2076: CheckFeature(doc, mirror26, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
2078: stepName = "helpers.BasePlane"
2079: plane1 = BasePlane(doc, "XY")
2080: stepName = "doc.ProfileSets.Add"
2081: ps2 = doc.ProfileSets.Add()
2082: stepName = "ps2.Profiles.Add"
2083: profile3 = ps2.Profiles.Add(plane1)
2084: stepName = "profile3.Lines2d.AddBy2Points"
2085: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2086: stepName = "profile3.Lines2d.AddBy2Points"
2087: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2088: stepName = "profile3.Lines2d.AddBy2Points"
2089: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2090: stepName = "profile3.Lines2d.AddBy2Points"
2091: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2092: stepName = "profile3.Relations2d.AddKeypoint"
2093: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2094: stepName = "profile3.Relations2d.AddKeypoint"
2095: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2096: stepName = "profile3.Relations2d.AddKeypoint"
2097: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2098: stepName = "profile3.Relations2d.AddKeypoint"
2099: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2100: stepName = "profile3.Relations2d.AddFix"
2101: profile3.Relations2d.AddFix(line4)
2102: stepName = "profile3.Relations2d.AddFix"
2103: profile3.Relations2d.AddFix(line6)
2104: stepName = "profile3.Dimensions.Constraint"
2105: profile3.Dimensions.Constraint = False
2106: stepName = "profile3.Dimensions.AddLength"
2107: dimension8 = profile3.Dimensions.AddLength(line4)
2108: stepName = "profile3.Dimensions.AddLength"
2109: dimension9 = profile3.Dimensions.AddLength(line5)
2110: stepName = "profile3.End"
2111: validation10 = profile3.[End](8)
2112: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2113: stepName = "profile3.Visible"
2114: profile3.Visible = False
2115: stepName = "helpers.BodyVolume"
2116: volume11 = BodyVolume(doc)
2117: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2118: array52 = TypedArray("Profile", New Object() {profile3})
2119: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
2120: stepName = "helpers.CheckFeature"
2121: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2122: stepName = "model.ExtrudedProtrusions.Item"
2123: feature12 = model.ExtrudedProtrusions.Item(1)
2124: stepName = "helpers.FaceAt"
2125: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2126: stepName = "doc.RefPlanes.AddParallelByDistance"
2127: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2128: stepName = "doc.ProfileSets.Add"
2129: ps15 = doc.ProfileSets.Add()
2130: stepName = "ps15.Profiles.Add"
2131: profile16 = ps15.Profiles.Add(plane14)
2132: stepName = "profile16.Lines2d.AddBy2Points"
2133: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
2134: stepName = "profile16.Lines2d.AddBy2Points"
2135: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
2136: stepName = "profile16.Lines2d.AddBy2Points"
2137: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
2138: stepName = "profile16.Lines2d.AddBy2Points"
2139: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
2140: stepName = "profile16.Relations2d.AddKeypoint"
2141: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2142: stepName = "profile16.Relations2d.AddKeypoint"
2143: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2144: stepName = "profile16.Relations2d.AddKeypoint"
2145: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2146: stepName = "profile16.Relations2d.AddKeypoint"
2147: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2148: stepName = "profile16.Relations2d.AddFix"
2149: profile16.Relations2d.AddFix(line17)
2150: stepName = "profile16.Relations2d.AddFix"
2151: profile16.Relations2d.AddFix(line19)
2152: stepName = "profile16.Dimensions.Constraint"
2153: profile16.Dimensions.Constraint = False
2154: stepName = "profile16.Dimensions.AddLength"
2155: dimension21 = profile16.Dimensions.AddLength(line17)
2156: stepName = "profile16.Dimensions.AddLength"
2157: dimension22 = profile16.Dimensions.AddLength(line18)
2158: stepName = "profile16.End"
2159: validation23 = profile16.[End](1)
2160: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2161: stepName = "profile16.Visible"
2162: profile16.Visible = False
2163: stepName = "helpers.BodyVolume"
2164: volume25 = BodyVolume(doc)
2165: stepName = "model.ExtrudedProtrusions.AddFinite"
2166: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2167: stepName = "helpers.CheckFeature"
2168: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2169: stepName = "helpers.BasePlane"
2170: plane27 = BasePlane(doc, "XZ")
2171: stepName = "helpers.BodyVolume"
2172: volume28 = BodyVolume(doc)
2173: stepName = "model.MirrorCopies.Add"
2174: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2175: mirror26 = model.MirrorCopies.Add(plane27, 1, array53)
2176: stepName = "helpers.CheckFeature"
2177: CheckFeature(doc, mirror26, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
2179: stepName = "helpers.BasePlane"
2180: plane1 = BasePlane(doc, "XY")
2181: stepName = "doc.ProfileSets.Add"
2182: ps2 = doc.ProfileSets.Add()
2183: stepName = "ps2.Profiles.Add"
2184: profile3 = ps2.Profiles.Add(plane1)
2185: stepName = "profile3.Lines2d.AddBy2Points"
2186: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2187: stepName = "profile3.Relations2d.AddFix"
2188: profile3.Relations2d.AddFix(line4)
2189: stepName = "profile3.Dimensions.Constraint"
2190: profile3.Dimensions.Constraint = False
2191: stepName = "profile3.Dimensions.AddLength"
2192: dimension5 = profile3.Dimensions.AddLength(line4)
2193: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
2194: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
2195: stepName = "profile3.Relations2d.AddFix"
2196: profile3.Relations2d.AddFix(arc6)
2197: stepName = "profile3.Dimensions.Constraint"
2198: profile3.Dimensions.Constraint = False
2199: stepName = "profile3.Dimensions.AddCircularDiameter"
2200: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
2201: stepName = "profile3.Lines2d.AddBy2Points"
2202: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
2203: stepName = "profile3.Relations2d.AddFix"
2204: profile3.Relations2d.AddFix(line8)
2205: stepName = "profile3.Dimensions.Constraint"
2206: profile3.Dimensions.Constraint = False
2207: stepName = "profile3.Dimensions.AddLength"
2208: dimension9 = profile3.Dimensions.AddLength(line8)
2209: stepName = "profile3.End"
2210: validation10 = profile3.[End](8)
2211: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2212: stepName = "profile3.Visible"
2213: profile3.Visible = False
2214: stepName = "helpers.BasePlane"
2215: plane11 = BasePlane(doc, "YZ")
2216: stepName = "doc.ProfileSets.Add"
2217: ps12 = doc.ProfileSets.Add()
2218: stepName = "ps12.Profiles.Add"
2219: profile13 = ps12.Profiles.Add(plane11)
2220: stepName = "profile13.Circles2d.AddByCenterRadius"
2221: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
2222: stepName = "profile13.Relations2d.AddFix"
2223: profile13.Relations2d.AddFix(circle14)
2224: stepName = "profile13.Dimensions.Constraint"
2225: profile13.Dimensions.Constraint = False
2226: stepName = "profile13.Dimensions.AddCircularDiameter"
2227: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
2228: stepName = "profile13.End"
2229: validation16 = profile13.[End](1)
2230: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
2231: stepName = "profile13.Visible"
2232: profile13.Visible = False
2233: stepName = "helpers.BodyVolume"
2234: volume17 = BodyVolume(doc)
2235: stepName = "doc.Models.AddSweptProtrusion"
2236: array54 = TypedArray("Profile", New Object() {profile3})
2237: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2238: array56 = TypedArray("Profile", New Object() {profile13})
2239: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2240: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
2241: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
2242: stepName = "helpers.CheckFeature"
2243: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
2244: stepName = "model.SweptProtrusions.Item"
2245: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
2247: stepName = "helpers.BasePlane"
2248: plane1 = BasePlane(doc, "XY")
2249: stepName = "doc.ProfileSets.Add"
2250: ps2 = doc.ProfileSets.Add()
2251: stepName = "ps2.Profiles.Add"
2252: profile3 = ps2.Profiles.Add(plane1)
2253: stepName = "profile3.Lines2d.AddBy2Points"
2254: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
2255: stepName = "profile3.Relations2d.AddFix"
2256: profile3.Relations2d.AddFix(line4)
2257: stepName = "profile3.Dimensions.Constraint"
2258: profile3.Dimensions.Constraint = False
2259: stepName = "profile3.Dimensions.AddLength"
2260: dimension5 = profile3.Dimensions.AddLength(line4)
2261: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
2262: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
2263: stepName = "profile3.Relations2d.AddFix"
2264: profile3.Relations2d.AddFix(arc6)
2265: stepName = "profile3.Dimensions.Constraint"
2266: profile3.Dimensions.Constraint = False
2267: stepName = "profile3.Dimensions.AddCircularDiameter"
2268: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
2269: stepName = "profile3.Lines2d.AddBy2Points"
2270: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
2271: stepName = "profile3.Relations2d.AddFix"
2272: profile3.Relations2d.AddFix(line8)
2273: stepName = "profile3.Dimensions.Constraint"
2274: profile3.Dimensions.Constraint = False
2275: stepName = "profile3.Dimensions.AddLength"
2276: dimension9 = profile3.Dimensions.AddLength(line8)
2277: stepName = "profile3.End"
2278: validation10 = profile3.[End](8)
2279: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2280: stepName = "profile3.Visible"
2281: profile3.Visible = False
2282: stepName = "helpers.BasePlane"
2283: plane11 = BasePlane(doc, "YZ")
2284: stepName = "doc.ProfileSets.Add"
2285: ps12 = doc.ProfileSets.Add()
2286: stepName = "ps12.Profiles.Add"
2287: profile13 = ps12.Profiles.Add(plane11)
2288: stepName = "profile13.Circles2d.AddByCenterRadius"
2289: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
2290: stepName = "profile13.Relations2d.AddFix"
2291: profile13.Relations2d.AddFix(circle14)
2292: stepName = "profile13.Dimensions.Constraint"
2293: profile13.Dimensions.Constraint = False
2294: stepName = "profile13.Dimensions.AddCircularDiameter"
2295: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
2296: stepName = "profile13.End"
2297: validation16 = profile13.[End](1)
2298: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
2299: stepName = "profile13.Visible"
2300: profile13.Visible = False
2301: stepName = "helpers.BodyVolume"
2302: volume17 = BodyVolume(doc)
2303: stepName = "doc.Models.AddSweptProtrusion"
2304: array59 = TypedArray("Profile", New Object() {profile3})
2305: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2306: array61 = TypedArray("Profile", New Object() {profile13})
2307: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2308: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
2309: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
2310: stepName = "helpers.CheckFeature"
2311: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
2312: stepName = "model.SweptProtrusions.Item"
2313: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
2315: stepName = "helpers.BasePlane"
2316: plane1 = BasePlane(doc, "XY")
2317: stepName = "doc.ProfileSets.Add"
2318: ps2 = doc.ProfileSets.Add()
2319: stepName = "ps2.Profiles.Add"
2320: profile3 = ps2.Profiles.Add(plane1)
2321: stepName = "profile3.Lines2d.AddBy2Points"
2322: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
2323: stepName = "profile3.Lines2d.AddBy2Points"
2324: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
2325: stepName = "profile3.Lines2d.AddBy2Points"
2326: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
2327: stepName = "profile3.Lines2d.AddBy2Points"
2328: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
2329: stepName = "profile3.Relations2d.AddKeypoint"
2330: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2331: stepName = "profile3.Relations2d.AddKeypoint"
2332: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2333: stepName = "profile3.Relations2d.AddKeypoint"
2334: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2335: stepName = "profile3.Relations2d.AddKeypoint"
2336: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2337: stepName = "profile3.Relations2d.AddFix"
2338: profile3.Relations2d.AddFix(line4)
2339: stepName = "profile3.Relations2d.AddFix"
2340: profile3.Relations2d.AddFix(line6)
2341: stepName = "profile3.Dimensions.Constraint"
2342: profile3.Dimensions.Constraint = False
2343: stepName = "profile3.Dimensions.AddLength"
2344: dimension8 = profile3.Dimensions.AddLength(line4)
2345: stepName = "profile3.Dimensions.AddLength"
2346: dimension9 = profile3.Dimensions.AddLength(line5)
2347: stepName = "profile3.End"
2348: validation10 = profile3.[End](1)
2349: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2350: stepName = "profile3.Visible"
2351: profile3.Visible = False
2352: stepName = "helpers.BasePlane"
2353: plane11 = BasePlane(doc, "XY")
2354: stepName = "doc.RefPlanes.AddParallelByDistance"
2355: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
2356: stepName = "doc.ProfileSets.Add"
2357: ps13 = doc.ProfileSets.Add()
2358: stepName = "ps13.Profiles.Add"
2359: profile14 = ps13.Profiles.Add(plane12)
2360: stepName = "profile14.Circles2d.AddByCenterRadius"
2361: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
2362: stepName = "profile14.Relations2d.AddFix"
2363: profile14.Relations2d.AddFix(circle15)
2364: stepName = "profile14.Dimensions.Constraint"
2365: profile14.Dimensions.Constraint = False
2366: stepName = "profile14.Dimensions.AddCircularDiameter"
2367: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
2368: stepName = "profile14.End"
2369: validation17 = profile14.[End](1)
2370: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
2371: stepName = "profile14.Visible"
2372: profile14.Visible = False
2373: stepName = "helpers.BodyVolume"
2374: volume18 = BodyVolume(doc)
2375: stepName = "doc.Models.AddLoftedProtrusion"
2376: array64 = TypedArray("Profile", New Object() {profile3, profile14})
2377: array65 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2378: array66 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0}), TypedArray("Double", New Object() {0, 0})})
2379: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array64, array65, array66, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
2380: stepName = "helpers.CheckFeature"
2381: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
2382: stepName = "model.LoftedProtrusions.Item"
2383: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
2385: stepName = "helpers.BasePlane"
2386: plane1 = BasePlane(doc, "XY")
2387: stepName = "doc.ProfileSets.Add"
2388: ps2 = doc.ProfileSets.Add()
2389: stepName = "ps2.Profiles.Add"
2390: profile3 = ps2.Profiles.Add(plane1)
2391: stepName = "profile3.Lines2d.AddBy2Points"
2392: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
2393: stepName = "profile3.Lines2d.AddBy2Points"
2394: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
2395: stepName = "profile3.Lines2d.AddBy2Points"
2396: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
2397: stepName = "profile3.Lines2d.AddBy2Points"
2398: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
2399: stepName = "profile3.Relations2d.AddKeypoint"
2400: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2401: stepName = "profile3.Relations2d.AddKeypoint"
2402: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2403: stepName = "profile3.Relations2d.AddKeypoint"
2404: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2405: stepName = "profile3.Relations2d.AddKeypoint"
2406: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2407: stepName = "profile3.Relations2d.AddFix"
2408: profile3.Relations2d.AddFix(line4)
2409: stepName = "profile3.Relations2d.AddFix"
2410: profile3.Relations2d.AddFix(line6)
2411: stepName = "profile3.Dimensions.Constraint"
2412: profile3.Dimensions.Constraint = False
2413: stepName = "profile3.Dimensions.AddLength"
2414: dimension8 = profile3.Dimensions.AddLength(line4)
2415: stepName = "profile3.Dimensions.AddLength"
2416: dimension9 = profile3.Dimensions.AddLength(line5)
2417: stepName = "profile3.End"
2418: validation10 = profile3.[End](1)
2419: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2420: stepName = "profile3.Visible"
2421: profile3.Visible = False
2422: stepName = "helpers.BasePlane"
2423: plane11 = BasePlane(doc, "XY")
2424: stepName = "doc.RefPlanes.AddParallelByDistance"
2425: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
2426: stepName = "doc.ProfileSets.Add"
2427: ps13 = doc.ProfileSets.Add()
2428: stepName = "ps13.Profiles.Add"
2429: profile14 = ps13.Profiles.Add(plane12)
2430: stepName = "profile14.Circles2d.AddByCenterRadius"
2431: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
2432: stepName = "profile14.Relations2d.AddFix"
2433: profile14.Relations2d.AddFix(circle15)
2434: stepName = "profile14.Dimensions.Constraint"
2435: profile14.Dimensions.Constraint = False
2436: stepName = "profile14.Dimensions.AddCircularDiameter"
2437: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
2438: stepName = "profile14.End"
2439: validation17 = profile14.[End](1)
2440: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
2441: stepName = "profile14.Visible"
2442: profile14.Visible = False
2443: stepName = "helpers.BodyVolume"
2444: volume18 = BodyVolume(doc)
2445: stepName = "doc.Models.AddLoftedProtrusion"
2446: array67 = TypedArray("Profile", New Object() {profile3, profile14})
2447: array68 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
2448: array69 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0}), TypedArray("Double", New Object() {0, 0})})
2449: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array67, array68, array69, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
2450: stepName = "helpers.CheckFeature"
2451: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
2452: stepName = "model.LoftedProtrusions.Item"
2453: feature19 = model.LoftedProtrusions.Item(1)
            Case "P13a"
2455: stepName = "helpers.BasePlane"
2456: plane1 = BasePlane(doc, "XY")
2457: stepName = "doc.RefPlanes.AddParallelByDistance"
2458: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
2459: stepName = "doc.ProfileSets.Add"
2460: ps3 = doc.ProfileSets.Add()
2461: stepName = "ps3.Profiles.Add"
2462: profile4 = ps3.Profiles.Add(plane2)
2463: stepName = "profile4.Circles2d.AddByCenterRadius"
2464: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
2465: stepName = "profile4.Relations2d.AddFix"
2466: profile4.Relations2d.AddFix(circle5)
2467: stepName = "profile4.Dimensions.Constraint"
2468: profile4.Dimensions.Constraint = False
2469: stepName = "profile4.Dimensions.AddCircularDiameter"
2470: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
2471: stepName = "profile4.End"
2472: validation7 = profile4.[End](8)
2473: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
2474: stepName = "profile4.Visible"
2475: profile4.Visible = False
2476: stepName = "helpers.BodyVolume"
2477: volume8 = BodyVolume(doc)
2478: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2479: array70 = TypedArray("Profile", New Object() {profile4})
2480: model = doc.Models.AddFiniteExtrudedProtrusion(1, array70, PlaneSide(plane2, 2, 2), 0.005)
2481: stepName = "helpers.CheckFeature"
2482: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2483: stepName = "model.ExtrudedProtrusions.Item"
2484: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
2486: stepName = "helpers.BasePlane"
2487: plane1 = BasePlane(doc, "XY")
2488: stepName = "doc.RefPlanes.AddParallelByDistance"
2489: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
2490: stepName = "doc.ProfileSets.Add"
2491: ps3 = doc.ProfileSets.Add()
2492: stepName = "ps3.Profiles.Add"
2493: profile4 = ps3.Profiles.Add(plane2)
2494: stepName = "profile4.Circles2d.AddByCenterRadius"
2495: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
2496: stepName = "profile4.Relations2d.AddFix"
2497: profile4.Relations2d.AddFix(circle5)
2498: stepName = "profile4.Dimensions.Constraint"
2499: profile4.Dimensions.Constraint = False
2500: stepName = "profile4.Dimensions.AddCircularDiameter"
2501: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
2502: stepName = "profile4.End"
2503: validation7 = profile4.[End](8)
2504: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
2505: stepName = "profile4.Visible"
2506: profile4.Visible = False
2507: stepName = "helpers.BodyVolume"
2508: volume8 = BodyVolume(doc)
2509: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2510: array71 = TypedArray("Profile", New Object() {profile4})
2511: model = doc.Models.AddFiniteExtrudedProtrusion(1, array71, PlaneSide(plane2, 2, 2), 0.005)
2512: stepName = "helpers.CheckFeature"
2513: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2514: stepName = "model.ExtrudedProtrusions.Item"
2515: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P16a"
2517: stepName = "helpers.BasePlane"
2518: plane1 = BasePlane(doc, "XY")
2519: stepName = "doc.ProfileSets.Add"
2520: ps2 = doc.ProfileSets.Add()
2521: stepName = "ps2.Profiles.Add"
2522: profile3 = ps2.Profiles.Add(plane1)
2523: stepName = "profile3.Circles2d.AddByCenterRadius"
2524: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
2525: stepName = "profile3.Relations2d.AddFix"
2526: profile3.Relations2d.AddFix(circle4)
2527: stepName = "profile3.Dimensions.Constraint"
2528: profile3.Dimensions.Constraint = False
2529: stepName = "profile3.Dimensions.AddCircularDiameter"
2530: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2531: stepName = "profile3.End"
2532: validation6 = profile3.[End](8)
2533: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2534: stepName = "profile3.Visible"
2535: profile3.Visible = False
2536: stepName = "helpers.BodyVolume"
2537: volume7 = BodyVolume(doc)
2538: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2539: array72 = TypedArray("Profile", New Object() {profile3})
2540: model = doc.Models.AddFiniteExtrudedProtrusion(1, array72, PlaneSide(plane1, 2, 2), 0.02)
2541: stepName = "helpers.CheckFeature"
2542: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2543: stepName = "model.ExtrudedProtrusions.Item"
2544: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
2546: stepName = "helpers.BasePlane"
2547: plane1 = BasePlane(doc, "XY")
2548: stepName = "doc.ProfileSets.Add"
2549: ps2 = doc.ProfileSets.Add()
2550: stepName = "ps2.Profiles.Add"
2551: profile3 = ps2.Profiles.Add(plane1)
2552: stepName = "profile3.Lines2d.AddBy2Points"
2553: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2554: stepName = "profile3.Lines2d.AddBy2Points"
2555: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2556: stepName = "profile3.Lines2d.AddBy2Points"
2557: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2558: stepName = "profile3.Lines2d.AddBy2Points"
2559: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2560: stepName = "profile3.Relations2d.AddKeypoint"
2561: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2562: stepName = "profile3.Relations2d.AddKeypoint"
2563: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2564: stepName = "profile3.Relations2d.AddKeypoint"
2565: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2566: stepName = "profile3.Relations2d.AddKeypoint"
2567: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2568: stepName = "profile3.Relations2d.AddFix"
2569: profile3.Relations2d.AddFix(line4)
2570: stepName = "profile3.Relations2d.AddFix"
2571: profile3.Relations2d.AddFix(line6)
2572: stepName = "profile3.Dimensions.Constraint"
2573: profile3.Dimensions.Constraint = False
2574: stepName = "profile3.Dimensions.AddLength"
2575: dimension8 = profile3.Dimensions.AddLength(line4)
2576: stepName = "profile3.Dimensions.AddLength"
2577: dimension9 = profile3.Dimensions.AddLength(line5)
2578: stepName = "profile3.End"
2579: validation10 = profile3.[End](8)
2580: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2581: stepName = "profile3.Visible"
2582: profile3.Visible = False
2583: stepName = "doc.SetGlobalParameter"
2584: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2585: stepName = "doc.SetGlobalParameter"
2586: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2587: stepName = "doc.SetGlobalParameter"
2588: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2589: stepName = "helpers.BodyVolume"
2590: volume11 = BodyVolume(doc)
2591: stepName = "doc.Models.AddBaseTab"
2592: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2593: stepName = "helpers.CheckFeature"
2594: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
2596: stepName = "helpers.BasePlane"
2597: plane1 = BasePlane(doc, "XY")
2598: stepName = "doc.ProfileSets.Add"
2599: ps2 = doc.ProfileSets.Add()
2600: stepName = "ps2.Profiles.Add"
2601: profile3 = ps2.Profiles.Add(plane1)
2602: stepName = "profile3.Lines2d.AddBy2Points"
2603: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2604: stepName = "profile3.Lines2d.AddBy2Points"
2605: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2606: stepName = "profile3.Lines2d.AddBy2Points"
2607: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2608: stepName = "profile3.Lines2d.AddBy2Points"
2609: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2610: stepName = "profile3.Relations2d.AddKeypoint"
2611: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2612: stepName = "profile3.Relations2d.AddKeypoint"
2613: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2614: stepName = "profile3.Relations2d.AddKeypoint"
2615: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2616: stepName = "profile3.Relations2d.AddKeypoint"
2617: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2618: stepName = "profile3.Relations2d.AddFix"
2619: profile3.Relations2d.AddFix(line4)
2620: stepName = "profile3.Relations2d.AddFix"
2621: profile3.Relations2d.AddFix(line6)
2622: stepName = "profile3.Dimensions.Constraint"
2623: profile3.Dimensions.Constraint = False
2624: stepName = "profile3.Dimensions.AddLength"
2625: dimension8 = profile3.Dimensions.AddLength(line4)
2626: stepName = "profile3.Dimensions.AddLength"
2627: dimension9 = profile3.Dimensions.AddLength(line5)
2628: stepName = "profile3.End"
2629: validation10 = profile3.[End](8)
2630: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2631: stepName = "profile3.Visible"
2632: profile3.Visible = False
2633: stepName = "doc.SetGlobalParameter"
2634: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
2635: stepName = "doc.SetGlobalParameter"
2636: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2637: stepName = "doc.SetGlobalParameter"
2638: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2639: stepName = "helpers.BodyVolume"
2640: volume11 = BodyVolume(doc)
2641: stepName = "doc.Models.AddBaseTab"
2642: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2643: stepName = "helpers.CheckFeature"
2644: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
2646: stepName = "helpers.BasePlane"
2647: plane1 = BasePlane(doc, "XY")
2648: stepName = "doc.ProfileSets.Add"
2649: ps2 = doc.ProfileSets.Add()
2650: stepName = "ps2.Profiles.Add"
2651: profile3 = ps2.Profiles.Add(plane1)
2652: stepName = "profile3.Lines2d.AddBy2Points"
2653: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2654: stepName = "profile3.Lines2d.AddBy2Points"
2655: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2656: stepName = "profile3.Lines2d.AddBy2Points"
2657: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2658: stepName = "profile3.Lines2d.AddBy2Points"
2659: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2660: stepName = "profile3.Relations2d.AddKeypoint"
2661: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2662: stepName = "profile3.Relations2d.AddKeypoint"
2663: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2664: stepName = "profile3.Relations2d.AddKeypoint"
2665: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2666: stepName = "profile3.Relations2d.AddKeypoint"
2667: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2668: stepName = "profile3.Relations2d.AddFix"
2669: profile3.Relations2d.AddFix(line4)
2670: stepName = "profile3.Relations2d.AddFix"
2671: profile3.Relations2d.AddFix(line6)
2672: stepName = "profile3.Dimensions.Constraint"
2673: profile3.Dimensions.Constraint = False
2674: stepName = "profile3.Dimensions.AddLength"
2675: dimension8 = profile3.Dimensions.AddLength(line4)
2676: stepName = "profile3.Dimensions.AddLength"
2677: dimension9 = profile3.Dimensions.AddLength(line5)
2678: stepName = "profile3.End"
2679: validation10 = profile3.[End](8)
2680: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2681: stepName = "profile3.Visible"
2682: profile3.Visible = False
2683: stepName = "doc.SetGlobalParameter"
2684: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2685: stepName = "doc.SetGlobalParameter"
2686: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2687: stepName = "doc.SetGlobalParameter"
2688: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2689: stepName = "helpers.BodyVolume"
2690: volume11 = BodyVolume(doc)
2691: stepName = "doc.Models.AddBaseTab"
2692: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2693: stepName = "helpers.CheckFeature"
2694: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
2695: stepName = "helpers.EdgeAt"
2696: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
2697: stepName = "helpers.FlangeDiagnostic"
2698: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
2699: stepName = "helpers.BodyVolume"
2700: volume15 = BodyVolume(doc)
2701: stepName = "model.Flanges.Add"
2702: flange14 = model.Flanges.Add(edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"))
2703: stepName = "helpers.CheckFeature"
2704: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02b"
2706: stepName = "helpers.BasePlane"
2707: plane1 = BasePlane(doc, "XY")
2708: stepName = "doc.ProfileSets.Add"
2709: ps2 = doc.ProfileSets.Add()
2710: stepName = "ps2.Profiles.Add"
2711: profile3 = ps2.Profiles.Add(plane1)
2712: stepName = "profile3.Lines2d.AddBy2Points"
2713: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2714: stepName = "profile3.Lines2d.AddBy2Points"
2715: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2716: stepName = "profile3.Lines2d.AddBy2Points"
2717: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2718: stepName = "profile3.Lines2d.AddBy2Points"
2719: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2720: stepName = "profile3.Relations2d.AddKeypoint"
2721: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2722: stepName = "profile3.Relations2d.AddKeypoint"
2723: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2724: stepName = "profile3.Relations2d.AddKeypoint"
2725: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2726: stepName = "profile3.Relations2d.AddKeypoint"
2727: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2728: stepName = "profile3.Relations2d.AddFix"
2729: profile3.Relations2d.AddFix(line4)
2730: stepName = "profile3.Relations2d.AddFix"
2731: profile3.Relations2d.AddFix(line6)
2732: stepName = "profile3.Dimensions.Constraint"
2733: profile3.Dimensions.Constraint = False
2734: stepName = "profile3.Dimensions.AddLength"
2735: dimension8 = profile3.Dimensions.AddLength(line4)
2736: stepName = "profile3.Dimensions.AddLength"
2737: dimension9 = profile3.Dimensions.AddLength(line5)
2738: stepName = "profile3.End"
2739: validation10 = profile3.[End](8)
2740: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2741: stepName = "profile3.Visible"
2742: profile3.Visible = False
2743: stepName = "doc.SetGlobalParameter"
2744: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2745: stepName = "doc.SetGlobalParameter"
2746: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2747: stepName = "doc.SetGlobalParameter"
2748: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2749: stepName = "helpers.BodyVolume"
2750: volume11 = BodyVolume(doc)
2751: stepName = "doc.Models.AddBaseTab"
2752: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2753: stepName = "helpers.CheckFeature"
2754: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
2755: stepName = "helpers.EdgeAt"
2756: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
2757: stepName = "helpers.FlangeDiagnostic"
2758: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.025, 0.001, 0.44, 1.5707963267948966)
2759: stepName = "helpers.BodyVolume"
2760: volume15 = BodyVolume(doc)
2761: stepName = "model.Flanges.Add"
2762: flange14 = model.Flanges.Add(edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.025, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"))
2763: stepName = "helpers.CheckFeature"
2764: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02c"
2766: stepName = "helpers.BasePlane"
2767: plane1 = BasePlane(doc, "XY")
2768: stepName = "doc.ProfileSets.Add"
2769: ps2 = doc.ProfileSets.Add()
2770: stepName = "ps2.Profiles.Add"
2771: profile3 = ps2.Profiles.Add(plane1)
2772: stepName = "profile3.Lines2d.AddBy2Points"
2773: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2774: stepName = "profile3.Lines2d.AddBy2Points"
2775: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2776: stepName = "profile3.Lines2d.AddBy2Points"
2777: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2778: stepName = "profile3.Lines2d.AddBy2Points"
2779: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2780: stepName = "profile3.Relations2d.AddKeypoint"
2781: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2782: stepName = "profile3.Relations2d.AddKeypoint"
2783: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2784: stepName = "profile3.Relations2d.AddKeypoint"
2785: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2786: stepName = "profile3.Relations2d.AddKeypoint"
2787: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2788: stepName = "profile3.Relations2d.AddFix"
2789: profile3.Relations2d.AddFix(line4)
2790: stepName = "profile3.Relations2d.AddFix"
2791: profile3.Relations2d.AddFix(line6)
2792: stepName = "profile3.Dimensions.Constraint"
2793: profile3.Dimensions.Constraint = False
2794: stepName = "profile3.Dimensions.AddLength"
2795: dimension8 = profile3.Dimensions.AddLength(line4)
2796: stepName = "profile3.Dimensions.AddLength"
2797: dimension9 = profile3.Dimensions.AddLength(line5)
2798: stepName = "profile3.End"
2799: validation10 = profile3.[End](8)
2800: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2801: stepName = "profile3.Visible"
2802: profile3.Visible = False
2803: stepName = "doc.SetGlobalParameter"
2804: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2805: stepName = "doc.SetGlobalParameter"
2806: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2807: stepName = "doc.SetGlobalParameter"
2808: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2809: stepName = "helpers.BodyVolume"
2810: volume11 = BodyVolume(doc)
2811: stepName = "doc.Models.AddBaseTab"
2812: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2813: stepName = "helpers.CheckFeature"
2814: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
2815: stepName = "helpers.EdgeAt"
2816: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
2817: stepName = "helpers.FlangeDiagnostic"
2818: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.0471975511965976)
2819: stepName = "helpers.BodyVolume"
2820: volume15 = BodyVolume(doc)
2821: stepName = "model.Flanges.Add"
2822: flange14 = model.Flanges.Add(edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"))
2823: stepName = "helpers.CheckFeature"
2824: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S13a"
2826: stepName = "helpers.BasePlane"
2827: plane1 = BasePlane(doc, "XY")
2828: stepName = "doc.ProfileSets.Add"
2829: ps2 = doc.ProfileSets.Add()
2830: stepName = "ps2.Profiles.Add"
2831: profile3 = ps2.Profiles.Add(plane1)
2832: stepName = "profile3.Lines2d.AddBy2Points"
2833: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2834: stepName = "profile3.Lines2d.AddBy2Points"
2835: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2836: stepName = "profile3.Lines2d.AddBy2Points"
2837: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2838: stepName = "profile3.Lines2d.AddBy2Points"
2839: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2840: stepName = "profile3.Relations2d.AddKeypoint"
2841: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2842: stepName = "profile3.Relations2d.AddKeypoint"
2843: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2844: stepName = "profile3.Relations2d.AddKeypoint"
2845: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2846: stepName = "profile3.Relations2d.AddKeypoint"
2847: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2848: stepName = "profile3.Relations2d.AddFix"
2849: profile3.Relations2d.AddFix(line4)
2850: stepName = "profile3.Relations2d.AddFix"
2851: profile3.Relations2d.AddFix(line6)
2852: stepName = "profile3.Dimensions.Constraint"
2853: profile3.Dimensions.Constraint = False
2854: stepName = "profile3.Dimensions.AddLength"
2855: dimension8 = profile3.Dimensions.AddLength(line4)
2856: stepName = "profile3.Dimensions.AddLength"
2857: dimension9 = profile3.Dimensions.AddLength(line5)
2858: stepName = "profile3.End"
2859: validation10 = profile3.[End](8)
2860: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2861: stepName = "profile3.Visible"
2862: profile3.Visible = False
2863: stepName = "doc.SetGlobalParameter"
2864: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2865: stepName = "doc.SetGlobalParameter"
2866: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2867: stepName = "doc.SetGlobalParameter"
2868: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2869: stepName = "helpers.BodyVolume"
2870: volume11 = BodyVolume(doc)
2871: stepName = "doc.Models.AddBaseTab"
2872: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2873: stepName = "helpers.CheckFeature"
2874: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
2875: stepName = "helpers.FaceAt"
2876: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
2877: stepName = "doc.RefPlanes.AddParallelByDistance"
2878: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2879: stepName = "doc.ProfileSets.Add"
2880: ps14 = doc.ProfileSets.Add()
2881: stepName = "ps14.Profiles.Add"
2882: profile15 = ps14.Profiles.Add(plane13)
2883: stepName = "profile15.Holes2d.Add"
2884: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
2885: stepName = "profile15.End"
2886: validation17 = profile15.[End](1)
2887: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
2888: stepName = "profile15.Visible"
2889: profile15.Visible = False
2890: stepName = "doc.HoleDataCollection.Add"
2891: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2892: stepName = "helpers.BodyVolume"
2893: volume20 = BodyVolume(doc)
2894: stepName = "model.Holes.AddThroughAll"
2895: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
2896: stepName = "helpers.CheckFeature"
2897: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
2899: stepName = "helpers.BasePlane"
2900: plane1 = BasePlane(doc, "XY")
2901: stepName = "doc.ProfileSets.Add"
2902: ps2 = doc.ProfileSets.Add()
2903: stepName = "ps2.Profiles.Add"
2904: profile3 = ps2.Profiles.Add(plane1)
2905: stepName = "profile3.Lines2d.AddBy2Points"
2906: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
2907: stepName = "profile3.Lines2d.AddBy2Points"
2908: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
2909: stepName = "profile3.Lines2d.AddBy2Points"
2910: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
2911: stepName = "profile3.Lines2d.AddBy2Points"
2912: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2913: stepName = "profile3.Relations2d.AddKeypoint"
2914: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2915: stepName = "profile3.Relations2d.AddKeypoint"
2916: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2917: stepName = "profile3.Relations2d.AddKeypoint"
2918: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2919: stepName = "profile3.Relations2d.AddKeypoint"
2920: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2921: stepName = "profile3.Relations2d.AddFix"
2922: profile3.Relations2d.AddFix(line4)
2923: stepName = "profile3.Relations2d.AddFix"
2924: profile3.Relations2d.AddFix(line6)
2925: stepName = "profile3.Dimensions.Constraint"
2926: profile3.Dimensions.Constraint = False
2927: stepName = "profile3.Dimensions.AddLength"
2928: dimension8 = profile3.Dimensions.AddLength(line4)
2929: stepName = "profile3.Dimensions.AddLength"
2930: dimension9 = profile3.Dimensions.AddLength(line5)
2931: stepName = "profile3.End"
2932: validation10 = profile3.[End](8)
2933: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2934: stepName = "profile3.Visible"
2935: profile3.Visible = False
2936: stepName = "doc.SetGlobalParameter"
2937: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
2938: stepName = "doc.SetGlobalParameter"
2939: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
2940: stepName = "doc.SetGlobalParameter"
2941: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
2942: stepName = "helpers.BodyVolume"
2943: volume11 = BodyVolume(doc)
2944: stepName = "doc.Models.AddBaseTab"
2945: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
2946: stepName = "helpers.CheckFeature"
2947: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
2948: stepName = "helpers.FaceAt"
2949: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
2950: stepName = "doc.RefPlanes.AddParallelByDistance"
2951: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2952: stepName = "doc.ProfileSets.Add"
2953: ps14 = doc.ProfileSets.Add()
2954: stepName = "ps14.Profiles.Add"
2955: profile15 = ps14.Profiles.Add(plane13)
2956: stepName = "profile15.Holes2d.Add"
2957: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
2958: stepName = "profile15.End"
2959: validation17 = profile15.[End](1)
2960: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
2961: stepName = "profile15.Visible"
2962: profile15.Visible = False
2963: stepName = "doc.HoleDataCollection.Add"
2964: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2965: stepName = "helpers.BodyVolume"
2966: volume20 = BodyVolume(doc)
2967: stepName = "model.Holes.AddThroughAll"
2968: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
2969: stepName = "helpers.CheckFeature"
2970: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
2971: stepName = "helpers.BasePlane"
2972: plane21 = BasePlane(doc, "XY")
2973: stepName = "helpers.BodyVolume"
2974: volume23 = BodyVolume(doc)
2975: stepName = "model.Patterns.AddByRectangular"
2976: array73 = TypedArray("Hole", New Object() {hole19})
2977: pattern22 = model.Patterns.AddByRectangular(1, array73, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2978: stepName = "helpers.CheckFeature"
2979: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "A01a"
2981: stepName = "helpers.Dependency"
2982: filename1 = Dependency("P01a")
2983: stepName = "doc.Occurrences.AddByFilename"
2984: occurrence2 = doc.Occurrences.AddByFilename(filename1)
2985: stepName = "helpers.ClearInitialRelations"
2986: ClearInitialRelations(occurrence2)
2987: stepName = "occurrence2.PutTransform"
2988: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
2989: stepName = "doc.Relations3d.AddGround"
2990: ground3 = doc.Relations3d.AddGround(occurrence2)
2991: stepName = "helpers.Dependency"
2992: filename4 = Dependency("P02a")
2993: stepName = "doc.Occurrences.AddByFilename"
2994: occurrence5 = doc.Occurrences.AddByFilename(filename4)
2995: stepName = "helpers.ClearInitialRelations"
2996: ClearInitialRelations(occurrence5)
2997: stepName = "occurrence5.PutTransform"
2998: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
            Case "A01b"
3000: stepName = "helpers.Dependency"
3001: filename1 = Dependency("P01a")
3002: stepName = "doc.Occurrences.AddByFilename"
3003: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3004: stepName = "helpers.ClearInitialRelations"
3005: ClearInitialRelations(occurrence2)
3006: stepName = "occurrence2.PutTransform"
3007: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3008: stepName = "doc.Relations3d.AddGround"
3009: ground3 = doc.Relations3d.AddGround(occurrence2)
3010: stepName = "helpers.Dependency"
3011: filename4 = Dependency("P02a")
3012: stepName = "doc.Occurrences.AddByFilename"
3013: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3014: stepName = "helpers.ClearInitialRelations"
3015: ClearInitialRelations(occurrence5)
3016: stepName = "occurrence5.PutTransform"
3017: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3018: stepName = "ground3.Delete"
3019: ground3.Delete()
            Case "A01c"
3021: stepName = "helpers.Dependency"
3022: filename1 = Dependency("P01a")
3023: stepName = "doc.Occurrences.AddByFilename"
3024: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3025: stepName = "helpers.ClearInitialRelations"
3026: ClearInitialRelations(occurrence2)
3027: stepName = "occurrence2.PutTransform"
3028: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3029: stepName = "doc.Relations3d.AddGround"
3030: ground3 = doc.Relations3d.AddGround(occurrence2)
3031: stepName = "helpers.Dependency"
3032: filename4 = Dependency("P02a")
3033: stepName = "doc.Occurrences.AddByFilename"
3034: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3035: stepName = "helpers.ClearInitialRelations"
3036: ClearInitialRelations(occurrence5)
3037: stepName = "occurrence5.PutTransform"
3038: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3039: stepName = "doc.Relations3d.AddGround"
3040: ground6 = doc.Relations3d.AddGround(occurrence5)
            Case "A01d"
3042: stepName = "helpers.Dependency"
3043: filename1 = Dependency("P01a")
3044: stepName = "doc.Occurrences.AddByFilename"
3045: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3046: stepName = "helpers.ClearInitialRelations"
3047: ClearInitialRelations(occurrence2)
3048: stepName = "occurrence2.PutTransform"
3049: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3050: stepName = "doc.Relations3d.AddGround"
3051: ground3 = doc.Relations3d.AddGround(occurrence2)
3052: stepName = "helpers.Dependency"
3053: filename4 = Dependency("P02a")
3054: stepName = "doc.Occurrences.AddByFilename"
3055: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3056: stepName = "helpers.ClearInitialRelations"
3057: ClearInitialRelations(occurrence5)
3058: stepName = "occurrence5.PutTransform"
3059: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3060: stepName = "occurrence5.Visible"
3061: occurrence5.Visible = False
            Case "A02a"
3063: stepName = "helpers.Dependency"
3064: filename1 = Dependency("P01a")
3065: stepName = "doc.Occurrences.AddByFilename"
3066: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3067: stepName = "helpers.ClearInitialRelations"
3068: ClearInitialRelations(occurrence2)
3069: stepName = "occurrence2.PutTransform"
3070: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3071: stepName = "doc.Relations3d.AddGround"
3072: ground3 = doc.Relations3d.AddGround(occurrence2)
3073: stepName = "helpers.Dependency"
3074: filename4 = Dependency("P02a")
3075: stepName = "doc.Occurrences.AddByFilename"
3076: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3077: stepName = "helpers.ClearInitialRelations"
3078: ClearInitialRelations(occurrence5)
3079: stepName = "occurrence5.PutTransform"
3080: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3081: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3082: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
3083: stepName = "helpers.FaceAt"
3084: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
3085: stepName = "doc.CreateReference"
3086: reference8 = doc.CreateReference(occurrence5, face7)
3087: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3088: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
3089: stepName = "helpers.FaceAt"
3090: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
3091: stepName = "doc.CreateReference"
3092: reference11 = doc.CreateReference(occurrence2, face10)
3093: stepName = "doc.Relations3d.AddPlanar"
3094: array74 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
3095: array75 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
3096: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array74, array75)
3097: stepName = "relation12.FixedOffset"
3098: relation12.FixedOffset = True
3099: stepName = "relation12.Offset"
3100: relation12.Offset = 0.0
            Case "A02b"
3102: stepName = "helpers.Dependency"
3103: filename1 = Dependency("P01a")
3104: stepName = "doc.Occurrences.AddByFilename"
3105: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3106: stepName = "helpers.ClearInitialRelations"
3107: ClearInitialRelations(occurrence2)
3108: stepName = "occurrence2.PutTransform"
3109: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3110: stepName = "doc.Relations3d.AddGround"
3111: ground3 = doc.Relations3d.AddGround(occurrence2)
3112: stepName = "helpers.Dependency"
3113: filename4 = Dependency("P02a")
3114: stepName = "doc.Occurrences.AddByFilename"
3115: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3116: stepName = "helpers.ClearInitialRelations"
3117: ClearInitialRelations(occurrence5)
3118: stepName = "occurrence5.PutTransform"
3119: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3120: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3121: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
3122: stepName = "helpers.FaceAt"
3123: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
3124: stepName = "doc.CreateReference"
3125: reference8 = doc.CreateReference(occurrence5, face7)
3126: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3127: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
3128: stepName = "helpers.FaceAt"
3129: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
3130: stepName = "doc.CreateReference"
3131: reference11 = doc.CreateReference(occurrence2, face10)
3132: stepName = "doc.Relations3d.AddPlanar"
3133: array76 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
3134: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
3135: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array76, array77)
3136: stepName = "relation12.FixedOffset"
3137: relation12.FixedOffset = True
3138: stepName = "relation12.Offset"
3139: relation12.Offset = 0.005
            Case "A03a"
3141: stepName = "helpers.Dependency"
3142: filename1 = Dependency("P01a")
3143: stepName = "doc.Occurrences.AddByFilename"
3144: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3145: stepName = "helpers.ClearInitialRelations"
3146: ClearInitialRelations(occurrence2)
3147: stepName = "occurrence2.PutTransform"
3148: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3149: stepName = "doc.Relations3d.AddGround"
3150: ground3 = doc.Relations3d.AddGround(occurrence2)
3151: stepName = "helpers.Dependency"
3152: filename4 = Dependency("P02a")
3153: stepName = "doc.Occurrences.AddByFilename"
3154: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3155: stepName = "helpers.ClearInitialRelations"
3156: ClearInitialRelations(occurrence5)
3157: stepName = "occurrence5.PutTransform"
3158: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3159: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3160: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
3161: stepName = "helpers.FaceAt"
3162: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
3163: stepName = "doc.CreateReference"
3164: reference8 = doc.CreateReference(occurrence5, face7)
3165: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3166: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
3167: stepName = "helpers.FaceAt"
3168: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
3169: stepName = "doc.CreateReference"
3170: reference11 = doc.CreateReference(occurrence2, face10)
3171: stepName = "doc.Relations3d.AddPlanar"
3172: array78 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
3173: array79 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
3174: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array78, array79)
3175: stepName = "relation12.FixedOffset"
3176: relation12.FixedOffset = True
3177: stepName = "relation12.Offset"
3178: relation12.Offset = 0.0
            Case "A03b"
3180: stepName = "helpers.Dependency"
3181: filename1 = Dependency("P01a")
3182: stepName = "doc.Occurrences.AddByFilename"
3183: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3184: stepName = "helpers.ClearInitialRelations"
3185: ClearInitialRelations(occurrence2)
3186: stepName = "occurrence2.PutTransform"
3187: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3188: stepName = "doc.Relations3d.AddGround"
3189: ground3 = doc.Relations3d.AddGround(occurrence2)
3190: stepName = "helpers.Dependency"
3191: filename4 = Dependency("P02a")
3192: stepName = "doc.Occurrences.AddByFilename"
3193: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3194: stepName = "helpers.ClearInitialRelations"
3195: ClearInitialRelations(occurrence5)
3196: stepName = "occurrence5.PutTransform"
3197: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3198: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3199: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
3200: stepName = "helpers.FaceAt"
3201: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
3202: stepName = "doc.CreateReference"
3203: reference8 = doc.CreateReference(occurrence5, face7)
3204: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3205: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
3206: stepName = "helpers.FaceAt"
3207: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
3208: stepName = "doc.CreateReference"
3209: reference11 = doc.CreateReference(occurrence2, face10)
3210: stepName = "doc.Relations3d.AddPlanar"
3211: array80 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
3212: array81 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
3213: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array80, array81)
3214: stepName = "relation12.FixedOffset"
3215: relation12.FixedOffset = True
3216: stepName = "relation12.Offset"
3217: relation12.Offset = 0.005
            Case "A04a"
3219: stepName = "helpers.Dependency"
3220: filename1 = Dependency("P01a")
3221: stepName = "doc.Occurrences.AddByFilename"
3222: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3223: stepName = "helpers.ClearInitialRelations"
3224: ClearInitialRelations(occurrence2)
3225: stepName = "occurrence2.PutTransform"
3226: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3227: stepName = "doc.Relations3d.AddGround"
3228: ground3 = doc.Relations3d.AddGround(occurrence2)
3229: stepName = "helpers.Dependency"
3230: filename4 = Dependency("P02a")
3231: stepName = "doc.Occurrences.AddByFilename"
3232: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3233: stepName = "helpers.ClearInitialRelations"
3234: ClearInitialRelations(occurrence5)
3235: stepName = "occurrence5.PutTransform"
3236: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3237: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3238: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
3239: stepName = "helpers.FaceAt"
3240: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
3241: stepName = "doc.CreateReference"
3242: reference8 = doc.CreateReference(occurrence2, face7)
3243: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3244: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
3245: stepName = "helpers.FaceAt"
3246: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
3247: stepName = "doc.CreateReference"
3248: reference11 = doc.CreateReference(occurrence5, face10)
3249: stepName = "doc.Relations3d.AddAngular"
3250: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, reference8, reference11, 0.5235987755982988, True, True, True)
            Case "A04b"
3252: stepName = "helpers.Dependency"
3253: filename1 = Dependency("P01a")
3254: stepName = "doc.Occurrences.AddByFilename"
3255: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3256: stepName = "helpers.ClearInitialRelations"
3257: ClearInitialRelations(occurrence2)
3258: stepName = "occurrence2.PutTransform"
3259: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3260: stepName = "doc.Relations3d.AddGround"
3261: ground3 = doc.Relations3d.AddGround(occurrence2)
3262: stepName = "helpers.Dependency"
3263: filename4 = Dependency("P02a")
3264: stepName = "doc.Occurrences.AddByFilename"
3265: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3266: stepName = "helpers.ClearInitialRelations"
3267: ClearInitialRelations(occurrence5)
3268: stepName = "occurrence5.PutTransform"
3269: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
3270: stepName = "occurrence2.OccurrenceDocument.Models.Item"
3271: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
3272: stepName = "helpers.FaceAt"
3273: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
3274: stepName = "doc.CreateReference"
3275: reference8 = doc.CreateReference(occurrence2, face7)
3276: stepName = "occurrence5.OccurrenceDocument.Models.Item"
3277: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
3278: stepName = "helpers.FaceAt"
3279: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
3280: stepName = "doc.CreateReference"
3281: reference11 = doc.CreateReference(occurrence5, face10)
3282: stepName = "doc.Relations3d.AddAngular"
3283: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, reference8, reference11, 0.7853981633974483, True, True, True)
            Case "A07a"
3285: stepName = "helpers.Dependency"
3286: filename1 = Dependency("P01a")
3287: stepName = "doc.Occurrences.AddByFilename"
3288: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3289: stepName = "helpers.ClearInitialRelations"
3290: ClearInitialRelations(occurrence2)
3291: stepName = "occurrence2.PutTransform"
3292: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3293: stepName = "doc.Relations3d.AddGround"
3294: ground3 = doc.Relations3d.AddGround(occurrence2)
3295: stepName = "helpers.Dependency"
3296: filename4 = Dependency("P02a")
3297: stepName = "doc.Occurrences.AddByFilename"
3298: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3299: stepName = "helpers.ClearInitialRelations"
3300: ClearInitialRelations(occurrence5)
3301: stepName = "occurrence5.PutTransform"
3302: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
            Case "A07b"
3304: stepName = "helpers.Dependency"
3305: filename1 = Dependency("P01a")
3306: stepName = "doc.Occurrences.AddByFilename"
3307: occurrence2 = doc.Occurrences.AddByFilename(filename1)
3308: stepName = "helpers.ClearInitialRelations"
3309: ClearInitialRelations(occurrence2)
3310: stepName = "occurrence2.PutTransform"
3311: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
3312: stepName = "doc.Relations3d.AddGround"
3313: ground3 = doc.Relations3d.AddGround(occurrence2)
3314: stepName = "helpers.Dependency"
3315: filename4 = Dependency("P02a")
3316: stepName = "doc.Occurrences.AddByFilename"
3317: occurrence5 = doc.Occurrences.AddByFilename(filename4)
3318: stepName = "helpers.ClearInitialRelations"
3319: ClearInitialRelations(occurrence5)
3320: stepName = "occurrence5.PutTransform"
3321: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
            Case Else
3323: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
3326: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
3327: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
3338: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
3341: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
3342: If Cache.ContainsKey(name) Then Return Cache(name)
3343: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
3344: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
3346: Return result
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
