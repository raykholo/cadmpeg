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
    Public Const BuilderVersion As String = "2026.11.21.1"
    Public RunFolder As String
    Private currentRecipe As String
    Private currentStep As String
    Private Property stepName As String
        Get
16: Return currentStep
        End Get
        Set(ByVal value As String)
            currentStep=value
20: If RunFolder IsNot Nothing AndAlso Directory.Exists(RunFolder) Then
21: Dim serializer As New JavaScriptSerializer()
                File.WriteAllText(Path.Combine(RunFolder,"progress.log"),serializer.Serialize(New Dictionary(Of String,Object) From {{"id",currentRecipe},{"step",value}}))
            End If
        End Set
    End Property
    <System.Runtime.InteropServices.DllImport("oleaut32.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode, PreserveSig:=False)>
    Private Sub LoadTypeLibEx(ByVal filename As String, ByVal kind As Integer, ByRef library As System.Runtime.InteropServices.ComTypes.ITypeLib)
    End Sub
    Private programFolder As String
    Private apiTypes As New Dictionary(Of String, Type)()
    Private Sub ImportLibrary(ByVal filename As String)
        Try
33: Dim library As System.Runtime.InteropServices.ComTypes.ITypeLib = Nothing
34: LoadTypeLibEx(filename, 2, library)
35: Dim assembly As System.Reflection.Assembly = InteropSink.ConvertLibrary(library)
        For Each loaded As System.Reflection.Assembly In InteropSink.Cache.Values
            For Each item As Type In loaded.GetTypes()
38: If Not apiTypes.ContainsKey(item.Name) Then apiTypes.Add(item.Name, item)
            Next
        Next
        Catch ex As Exception
42: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Sub InitializeInterop(ByVal app As Object)
        Try
48: If programFolder IsNot Nothing Then Return
49: Dim processId As Integer = CInt(app.ProcessID)
50: If processId = 0 Then Throw New Exception("Cannot find running Solid Edge process")
51: Dim folder As String = Path.GetDirectoryName(System.Diagnostics.Process.GetProcessById(processId).MainModule.FileName)
52: ImportLibrary(Path.Combine(folder, "Part.tlb"))
53: ImportLibrary(Path.Combine(folder, "constant.tlb"))
        programFolder = folder
        Catch ex As Exception
56: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function ApiType(ByVal name As String) As Type
        Try
62: If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        ' Additional Solid Edge libraries are discovered under this running install.
        For Each filename As String In Directory.GetFiles(programFolder, "*.tlb")
65: ImportLibrary(filename)
66: If apiTypes.ContainsKey(name) Then Return apiTypes(name)
        Next
68: Throw New Exception("Installed type libraries have no type " & name)
        Catch ex As Exception
70: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function ApiConstant(ByVal group As String, ByVal name As String) As Object
        Try
76: Return [Enum].Parse(ApiType(group), name, False)
        Catch ex As Exception
78: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function TypedArray(ByVal name As String, ByVal items As Object()) As Array
        Try
84: Dim element As Type
        Select Case name
            Case "Double" : element = GetType(Double)
            Case "Int32" : element = GetType(Integer)
            Case "Object" : element = GetType(Object)
            Case Else : element = ApiType(name)
        End Select
91: If element IsNot GetType(Object) AndAlso Not element.IsInterface AndAlso Not element.IsPrimitive AndAlso Not element.IsEnum Then Throw New Exception("Expected an interface, numeric or Object array: " & name)
92: Dim result As Array = Array.CreateInstance(element, items.Length)
        For i As Integer = 0 To items.Length - 1
94: result.SetValue(If(element Is GetType(Integer), CType(Convert.ToInt32(items(i)), Object), items(i)), i)
        Next
96: Return result
        Catch ex As Exception
98: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
110: Return ex.HResult = -2147352571 OrElse ex.HResult = -2147024809
    End Function
    Private Sub LogDispatchFailure(ByVal ex As Exception, ByVal operation As String)
113: If Not DispatchError(ex) Then Return
        Try
115: Dim parts As String() = operation.Split("."c)
116: Dim owner As Type = ApiType(parts(parts.Length - 2))
            For Each method As System.Reflection.MethodInfo In owner.GetMethods()
118: If method.Name <> parts(parts.Length - 1) Then Continue For
119: Dim parameters As New List(Of String)()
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
130: Dim items(source.Length - 1) As Object
        source.CopyTo(items, 0)
132: If values AndAlso kind = 2 Then
            For i As Integer = 0 To items.Length - 1
                items(i) = [Enum].ToObject(ApiType("FeaturePropertyConstants"), Convert.ToInt32(items(i)))
            Next
        End If
137: Return TypedArray(If(values, If(kind = 0, "Int32", If(kind = 1, "Object", "FeaturePropertyConstants")), If(kind = 0, "Profile", "Object")), items)
    End Function
    Private Function ExactVolume(ByVal body As Object) As Double
        ' Body.Volume runs at a reduced default accuracy: on oblique curved geometry it is off by up to 0.2 percent
        ' (a 3D sweep read 300.25 against an exact 299.43). Full requested accuracy converges to the exact volume.
        Try
143: Dim volume, area, mass, achieved As Double, status As Integer
144: Dim cog(2), cov(2), moments(5), principal(2), axes(8), radii(2) As Double
            body.ComputePhysicalProperties(1.0, 1.0, volume, area, mass, cog, cov, moments, principal, axes, radii, achieved, status)
146: If status = 1 AndAlso volume > 0 AndAlso Not Double.IsNaN(volume) AndAlso Not Double.IsInfinity(volume) Then Return volume
            LogMessage("Exact volume status=" & CStr(status) & "; using Body.Volume")
        Catch ex As Exception
            LogMessage("Exact volume unavailable: " & SafeError(ex) & "; using Body.Volume")
        End Try
151: Return CDbl(body.Volume)
    End Function
    Private Function Path3D(ByVal doc As Object, ByVal points As Array) As Object
        Try
        ' One connected 3D polyline as locked lines; the sweep follows the composite curve derived from its edges.
156: Dim count As Integer = points.Length \ 3 - 1
157: If count < 1 Then Throw New Exception("A 3D path needs at least two points")
158: Dim sketch As Object = doc.Sketches3D.Add()
        sketch.Active = True
160: Dim lines(count - 1) As Object
        For i As Integer = 0 To count - 1
            lines(i) = sketch.Lines3D.Add(CDbl(points.GetValue(3 * i)), CDbl(points.GetValue(3 * i + 1)), CDbl(points.GetValue(3 * i + 2)), CDbl(points.GetValue(3 * i + 3)), CDbl(points.GetValue(3 * i + 4)), CDbl(points.GetValue(3 * i + 5)))
        Next
        For i As Integer = 0 To count - 1
            sketch.Sketch3DRelations.AddLock(lines(i))
        Next
        sketch.Active = False
168: Dim found As Object = sketch.Sketch3DFeature.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
169: If CInt(found.Count) <> count Then Throw New Exception("3D path has " & CStr(found.Count) & " edges; expected " & CStr(count))
170: Dim items(count - 1) As Object
        For i As Integer = 0 To count - 1
            items(i) = found.Item(i + 1)
        Next
174: Dim derived As Object = doc.Constructions.DerivedCurves.Add(count, TypedArray("Edge", items), ApiConstant("DerivedCurveTypeConstants", "igDCComposite"))
175: Return derived.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        Catch ex As Exception
177: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Sweep3D(ByVal doc As Object, ByVal path As Object, ByVal section As Object) As Object
        Try
        ' Edge-based trace curve (49), one profile-based cross section (48), material side igLeft, no start/end extents.
184: Dim args As Object() = {1, TypedArray("Object", New Object() {path}), TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igEdgeBasedCrossSection")}), 1, TypedArray("Profile", New Object() {section}), TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")}), TypedArray("Object", New Object() {New Double() {0, 0}}), Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0.0, Nothing}
185: Return InvokeModels(doc.Models, "AddSweptProtrusion", args)
        Catch ex As Exception
187: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function InvokeModels(ByVal models As Object, ByVal member As String, ByVal args As Object()) As Object
        ' Invoke the imported signature directly so Object parameters retain their VARIANT shape.
193: Dim method As System.Reflection.MethodInfo = ApiType("Models").GetMethod(member)
194: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
195: Dim actual(parameters.Length - 1) As Object
        For i As Integer = 0 To actual.Length - 1
            actual(i) = If(i < args.Length, args(Math.Min(i, args.Length - 1)), System.Reflection.Missing.Value)
        Next
199: Return method.Invoke(models, actual)
    End Function
    Private Function TrySectionShapes(ByVal models As Object, ByVal member As String, ByVal original As Object()) As Object
202: Dim section As Integer = If(member = "AddSweptProtrusion", 4, 1)
203: Dim origin As Integer = section + 2
204: Dim lastFailure As Exception = Nothing
205: Dim signatureLogged As Boolean = False
        LogMessage(member & " shapes: profiles 0=Profile[] 1=Object[]; types 0=Int32[] 1=Object[] of Int32 2=FeaturePropertyConstants[]; origins 0=Object[] of Double[2] 1=Double[n,2] 2=Nothing; maps 0=Nothing 1=empty Object[]")
        For profileKind As Integer = 0 To 1
        For typeKind As Integer = 0 To 2
        For originKind As Integer = 0 To 2
        For mapKind As Integer = 0 To 1
        For traceProfileKind As Integer = 0 To If(section = 4, 1, 0)
        For traceTypeKind As Integer = 0 To If(section = 4, 2, 0)
213: Dim args As Object() = DirectCast(original.Clone(), Object())
            args(section) = ArrayShape(DirectCast(original(section), Array), profileKind, False)
            args(section + 1) = ArrayShape(DirectCast(original(section + 1), Array), typeKind, True)
216: If section = 4 Then
                args(1) = ArrayShape(DirectCast(original(1), Array), traceProfileKind, False)
                args(2) = ArrayShape(DirectCast(original(2), Array), traceTypeKind, True)
            End If
220: If originKind = 1 Then
221: Dim pairs As Array = DirectCast(original(origin), Array)
222: Dim matrix(pairs.Length - 1, 1) As Double
                For i As Integer = 0 To pairs.Length - 1
224: Dim pair As Array = DirectCast(pairs.GetValue(i), Array)
                    matrix(i, 0) = CDbl(pair.GetValue(0))
                    matrix(i, 1) = CDbl(pair.GetValue(1))
                Next
                args(origin) = matrix
            ElseIf originKind = 2 Then
                args(origin) = Nothing
            End If
            args(origin + 1) = If(mapKind = 0, Nothing, New Object() {})
233: Dim shape As String = "profiles=" & profileKind & " types=" & typeKind & " origins=" & originKind & " maps=" & mapKind & " traceProfiles=" & traceProfileKind & " traceTypes=" & traceTypeKind
            Try
235: Dim result As Object = InvokeModels(models, member, args)
236: If result Is Nothing Then Throw New Exception(member & " returned Nothing")
                LogMessage(stepName & " accepted " & shape)
238: Return result
            Catch ex As Exception
240: If Not DispatchError(ex) Then Throw
241: If Not signatureLogged Then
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
254: Throw New Exception(member & " exhausted argument shapes", lastFailure)
    End Function
    Public Sub DiagnoseLoft(ByVal output As String)
257: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        Directory.CreateDirectory(output)
        RunFolder = output
260: Dim doc As Object = Nothing
261: Dim alerts As Boolean = CBool(app.DisplayAlerts)
        Try
            app.DisplayAlerts = False
264: doc = app.Documents.Add("SolidEdge.PartDocument")
265: doc.ModelingMode = 2
            InitializeInterop(app)
267: Dim first As Object = BasePlane(doc, "XY")
268: Dim second As Object = doc.RefPlanes.AddParallelByDistance(first, 0.02, ApiConstant("ReferenceElementConstants", "igNormalSide"))
269: Dim profiles As New List(Of Object)()
            For Each plane As Object In New Object() {first, second}
271: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
                profile.Circles2d.AddByCenterRadius(0.0, 0.0, 0.005)
273: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic circle validation failed")
                profiles.Add(profile)
            Next
276: stepName = "diagnose Models.AddLoftedProtrusion"
277: Dim none As Object = ApiConstant("FeaturePropertyConstants", "igNone")
278: Dim kinds As Array = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
279: Dim origins As Object() = {New Double() {0, 0}, New Double() {0, 0}}
280: Dim result As Object = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, TypedArray("Profile", profiles.ToArray()), kinds, origins, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), none, 0.0, Nothing, none, 0.0, Nothing, none, 0.0, none, 0.0})
            CheckFeature(doc, result, 0, "add", "diagnose Models.AddLoftedProtrusion", True)
            LogMessage("Diagnostic loft succeeded; volume=" & CStr(result.Body.Volume))
        Finally
            Try
285: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            Finally
                app.DisplayAlerts = alerts
            End Try
        End Try
    End Sub

    Private Function DiagnosticBaseTab(ByVal app As Object, ByRef doc As Object) As Object
293: doc = app.Documents.Add("SolidEdge.SheetMetalDocument")
294: doc.ModelingMode = 2
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
        doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
298: Dim plane As Object = BasePlane(doc, "XY")
299: Dim profile As Object = doc.ProfileSets.Add().Profiles.Add(plane)
300: Dim points As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
        For i As Integer = 0 To 3
302: Dim j As Integer = (i + 1) Mod 4
            profile.Lines2d.AddBy2Points(Coordinate(profile, points(i, 0), points(i, 1), 0, 0), Coordinate(profile, points(i, 0), points(i, 1), 0, 1), Coordinate(profile, points(j, 0), points(j, 1), 0, 0), Coordinate(profile, points(j, 0), points(j, 1), 0, 1))
        Next
        ' Join the corners like the builder's own profiles (line end = 1 to the next line's start = 0).
        For i As Integer = 1 To 4
            profile.Relations2d.AddKeypoint(profile.Lines2d.Item(i), 1, profile.Lines2d.Item((i Mod 4) + 1), 0)
        Next
309: If CInt(profile.End(1)) <> 0 Then Throw New Exception("Diagnostic tab profile invalid")
310: Dim model As Object = doc.Models.AddBaseTab(profile, PlaneSide(plane, 2, 2))
        CheckFeature(doc, model, 0, "add", "diagnostic base tab", True)
312: Return model
    End Function
    Private Sub DiagnosticReadings(ByVal doc As Object, ByVal model As Object, ByVal flange As Object, ByVal phase As String)
        Try
            LogMessage(phase & " Models.Item(1).Body.Volume=" & CStr(doc.Models.Item(1).Body.Volume))
        Catch ex As Exception
            LogMessage(phase & " Models.Item(1).Body.Volume unavailable: " & SafeError(ex))
        End Try
        Try
            LogMessage(phase & " model.Body.Volume=" & CStr(model.Body.Volume))
        Catch ex As Exception
            LogMessage(phase & " model.Body.Volume unavailable: " & SafeError(ex))
        End Try
        Try
            LogMessage(phase & " returned.Body.Volume=" & CStr(flange.Body.Volume))
        Catch ex As Exception
            LogMessage(phase & " returned.Body.Volume unavailable: " & SafeError(ex))
        End Try
        Try
331: Dim x1, y1, z1, x2, y2, z2 As Double
            flange.Range(x1, y1, z1, x2, y2, z2)
            LogMessage(phase & " returned.Range(m)=" & String.Join(",", New String() {CStr(x1), CStr(y1), CStr(z1), CStr(x2), CStr(y2), CStr(z2)}))
        Catch ex As Exception
            LogMessage(phase & " returned.Range unavailable: " & SafeError(ex))
        End Try
    End Sub
    Private Function DiagnosticArguments(ByVal method As System.Reflection.MethodInfo, ByVal edge As Object, ByVal face As Object, ByVal matchPlane As Object, ByVal side As String, ByVal thickness As String) As Object()
339: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
340: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
342: Dim p As System.Reflection.ParameterInfo = parameters(i)
343: Dim key As String = p.Name.ToLowerInvariant()
344: Dim v As Object = System.Reflection.Missing.Value
            Select Case key
                Case "plocatededge", "locatededge", "edge", "pedges", "edgearray" : v = edge
                Case "prefface", "referenceface", "matchface" : v = If(key = "matchface", matchPlane, face)
                Case "flangeside" : v = ApiConstant("FeaturePropertyConstants", side)
                Case "flangelength" : v = 0.02
                Case "thicknessside"
351: If thickness <> "missing" Then v = ApiConstant("FeaturePropertyConstants", thickness)
                Case "insideradius" : v = 0.001
                Case "neutralfactor" : v = 0.44
                Case "bendangle" : v = Math.PI / 2
                Case "flangetype" : v = ApiConstant("FeaturePropertyConstants", If(method.Name = "AddByMatchFace", "igFlangeMatchFace", "igFlangeFullEdge"))
                Case "offsettype", "matchfaceoffsettype" : v = ApiConstant("FeaturePropertyConstants", "igNone")
                Case "offsetvalue", "matchfaceoffsetvalue" : v = 0.0
                Case Else
359: If Not p.IsOptional Then
                        ' Deliberately log unmatched required inputs rather than inventing geometry.
                        LogMessage("UNBOUND required " & p.Name & ":" & p.ParameterType.ToString() & " supplied Nothing")
                        v = Nothing
                    End If
            End Select
            args(i) = v
366: Dim rendered As String = If(v Is System.Reflection.Missing.Value, "Missing", If(v Is Nothing, "Nothing", If(System.Runtime.InteropServices.Marshal.IsComObject(v), "COM geometry", Convert.ToString(v, Globalization.CultureInfo.InvariantCulture))))
            LogMessage("  " & p.Name & "=" & rendered)
        Next
369: Return BindFlangeArguments(method, args)
    End Function
    Private Function BindFlangeArguments(ByVal method As System.Reflection.MethodInfo, ByVal values As Object()) As Object()
372: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
373: If values.Length <> parameters.Length Then Throw New Exception("Flange argument count differs from installed signature")
374: Dim args(parameters.Length - 1) As Object
        For i As Integer = 0 To parameters.Length - 1
376: Dim p As System.Reflection.ParameterInfo = parameters(i)
377: Dim v As Object = values(i)
378: Dim target As Type = p.ParameterType
379: If target.IsByRef Then target = target.GetElementType()
380: If v IsNot Nothing AndAlso v IsNot System.Reflection.Missing.Value AndAlso target.IsEnum Then v = [Enum].ToObject(target, Convert.ToInt32(v))
            args(i) = v
        Next
383: Return args
    End Function
    Private Function InvokeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
386: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
387: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Public Sub DiagnoseFlange(ByVal output As String)
        Directory.CreateDirectory(output)
        RunFolder = output
392: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        InitializeInterop(app)
394: Dim alerts As Boolean = CBool(app.DisplayAlerts)
395: Dim methods As New List(Of System.Reflection.MethodInfo)()
        Try
            app.DisplayAlerts = False
            LogMessage("BEGIN flange diagnostic; volumes m^3; endpoints and ranges m; fresh document per attempt")
            ' Inventory first, including all creation members on Flanges and any flange member on Models.
            For Each owner As String In New String() {"Flanges", "Models", "EdgebarFeatures"}
                Try
402: Dim found As Integer = 0
                    For Each method As System.Reflection.MethodInfo In ApiType(owner).GetMethods()
404: If method.Name.IndexOf("Flange", StringComparison.OrdinalIgnoreCase) < 0 AndAlso Not (owner = "Flanges" AndAlso method.Name.StartsWith("Add")) Then Continue For
                        found += 1
406: Dim parameters As New List(Of String)()
                        For Each p As System.Reflection.ParameterInfo In method.GetParameters()
                            parameters.Add(p.Name & ":" & p.ParameterType.ToString() & If(p.IsOptional, " optional", " required"))
                        Next
                        LogMessage("INSTALLED " & owner & "." & method.Name & "(" & String.Join(", ", parameters.ToArray()) & ") -> " & method.ReturnType.ToString())
411: If method.Name.StartsWith("Add") Then methods.Add(method)
                    Next
                    LogMessage(owner & " matching methods=" & CStr(found))
                Catch ex As Exception
                    LogMessage(owner & " inventory unavailable: " & SafeError(ex))
                End Try
            Next
            ' Eight straight perimeter edges: four at z=.002 and four at z=0.
419: Dim corners As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
420: Dim attempt As Integer = 0
            For Each method As System.Reflection.MethodInfo In methods
            For Each z As Double In New Double() {0.002, 0.0}
            For edgeIndex As Integer = 0 To 3
            For Each side As String In New String() {"igLeft", "igRight"}
            For Each thickness As String In New String() {"igLeft", "igRight", "missing"}
            For Each recompute As Boolean In New Boolean() {False, True}
                attempt += 1
428: Dim doc As Object = Nothing, model As Object = Nothing, flange As Object = Nothing
429: Dim label As String = "case=" & CStr(attempt) & " " & method.DeclaringType.Name & "." & method.Name & " edge=" & CStr(edgeIndex) & " z=" & CStr(z) & " side=" & side & " thickness=" & thickness & " recompute=" & CStr(recompute)
                LogMessage(label)
                Try
                    model = DiagnosticBaseTab(app, doc)
                    DiagnosticReadings(doc, model, Nothing, "before")
434: Dim j As Integer = (edgeIndex + 1) Mod 4
435: Dim x As Double = (corners(edgeIndex, 0) + corners(j, 0)) / 2
436: Dim y As Double = (corners(edgeIndex, 1) + corners(j, 1)) / 2
437: Dim edge As Object = EdgeAt(model, x, y, z, If(edgeIndex Mod 2 = 0, 0, 1))
438: Dim a(2), b(2) As Double
                    edge.StartVertex.GetPointData(a)
                    edge.EndVertex.GetPointData(b)
                    LogMessage("selected endpoints(m)=" & String.Join(",", Array.ConvertAll(a, Function(v) CStr(v))) & " -> " & String.Join(",", Array.ConvertAll(b, Function(v) CStr(v))))
442: Dim face As Object = FaceAt(model, x, y, z, 0, 0, If(z > 0, 1, -1))
443: Dim matchPlane As Object = Nothing
444: If method.Name = "AddByMatchFace" Then
445: Dim axis As Integer = If(edgeIndex Mod 2 = 0, 1, 0)
446: Dim base As Object = BasePlane(doc, If(axis = 1, "XZ", "YZ"))
447: Dim location As Double = If(axis = 1, y, x)
448: Dim sign As Integer = If(edgeIndex = 0 OrElse edgeIndex = 3, -1, 1)
449: Dim offset As Double = location + sign * 0.02
                        matchPlane = doc.RefPlanes.AddParallelByDistance(base, Math.Abs(offset), PlaneSide(base, axis, If(offset >= 0, 2, 1)))
                        LogMessage("MatchFace reference plane offset(m)=" & CStr(offset))
                    End If
453: Dim owner As Object = Nothing
                    Select Case method.DeclaringType.Name
                        Case "Flanges" : owner = model.Flanges
                        Case "Models" : owner = doc.Models
                        Case "EdgebarFeatures"
                            Try
                                owner = model.EdgebarFeatures
                            Catch ex As Exception
                                owner = doc.EdgebarFeatures
                            End Try
                        Case Else : Throw New Exception("Unsupported declaring interface " & method.DeclaringType.Name)
                    End Select
465: Dim args As Object() = DiagnosticArguments(method, edge, face, matchPlane, side, thickness)
                    Try
                        flange = method.Invoke(owner, args)
                        LogMessage("creation returned " & If(flange Is Nothing, "Nothing", "object"))
                    Catch ex As Exception
                        LogMessage("creation failed: " & SafeError(ex))
                    End Try
472: If recompute Then
                        Try
                            doc.Recompute()
                            LogMessage("Recompute completed")
                        Catch ex As Exception
                            LogMessage("Recompute unavailable: " & SafeError(ex))
                        End Try
                    End If
                    DiagnosticReadings(doc, model, flange, "after")
                Catch ex As Exception
                    LogMessage(label & " failed: " & SafeError(ex))
                Finally
484: If doc IsNot Nothing Then
                        Try
486: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
                            LogMessage("close failed: " & SafeError(ex))
                        End Try
                    End If
                End Try
            Next
            Next
            Next
            Next
            Next
            Next
            LogMessage("END flange diagnostic; attempts=" & CStr(attempt))
        Finally
            app.DisplayAlerts = alerts
        End Try
    End Sub

    Private Sub ValidateLoftSections(ByVal profiles As Array, ByVal planes As Array)
        For i As Integer = 0 To planes.Length - 1
506: Dim normal(2), root(2) As Double
507: Dim plane As Object = planes.GetValue(i)
508: plane.GetNormal(normal)
509: plane.GetRootPoint(root)
            LogMessage("Loft section " & CStr(i) & " root(m)=" & String.Join(",", Array.ConvertAll(root, Function(v) CStr(v))) & " normal=" & String.Join(",", Array.ConvertAll(normal, Function(v) CStr(v))))
            For j As Integer = 0 To i - 1
512: Dim otherNormal(2), otherRoot(2) As Double
513: Dim other As Object = planes.GetValue(j)
                other.GetNormal(otherNormal)
                other.GetRootPoint(otherRoot)
516: Dim dot As Double = 0, distance As Double = 0
                For k As Integer = 0 To 2
                    dot += normal(k) * otherNormal(k)
                    distance += normal(k) * (root(k) - otherRoot(k))
                Next
521: If Math.Abs(dot) > 0.999999 AndAlso Math.Abs(distance) < 0.0000001 Then Throw New Exception("Coincident loft section planes")
            Next
        Next
    End Sub

    Private Function BodyVolume(ByVal doc As Object) As Double
527: Dim total As Double = 0
        For i As Integer = 1 To doc.Models.Count
529: Dim volume As Double = CDbl(doc.Models.Item(i).Body.Volume)
530: If Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid body volume")
            total += volume
        Next
533: Return total
    End Function
    Private Sub CheckFeature(ByVal doc As Object, ByVal feature As Object, ByVal before As Double, ByVal effect As String, ByVal label As String, ByVal isModel As Boolean)
        ' Real Solid Edge 2026: reading Status (or a Model's Features) on a good feature can raise E_FAIL, and
        ' Status codes vary by feature type. The volume change is the dependable signal: a feature that leaves
        ' the body unchanged (or an additive one that does not add) is a silent failure.
539: If feature Is Nothing Then Throw New Exception(label & ": returned no feature")
540: Dim after As Double = BodyVolume(doc)
541: Dim tolerance As Double = Math.Max(0.000000000000001, Math.Abs(before) * 0.000000001)
542: If Math.Abs(after - before) <= tolerance OrElse (effect = "add" AndAlso after <= before + tolerance) Then Throw New Exception(label & ": feature changed nothing or did not add material; volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
543: If label = "model.Flanges.Add" Then
544: Dim low(2), high(2) As Double
            doc.Models.Item(1).Body.GetRange(low, high)
546: If (flangeDirection = "+Z" AndAlso high(2) <= flangeBeforeHigh(2) + 0.0000001) OrElse (flangeDirection = "-Z" AndAlso low(2) >= flangeBeforeLow(2) - 0.0000001) Then Throw New Exception(label & ": flange did not grow in requested direction " & flangeDirection)
        End If
    End Sub
    Private flangeBeforeLow(2), flangeBeforeHigh(2) As Double
    Private flangeDirection As String
    Private Function FlangeDiagnostic(ByVal model As Object, ByVal direction As String, ByVal edge As Object, ByVal side As Object, ByVal height As Double, ByVal radius As Double, ByVal neutral As Double, ByVal angle As Double) As Object
552: Dim start(2), finish(2) As Double
        flangeDirection = direction
        model.Body.GetRange(flangeBeforeLow, flangeBeforeHigh)
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        flangeDiagnosticText = "Flanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); args=[pLocatedEdge=chosen edge, FlangeSide=" & CStr(side) & ", FlangeLength(m)=" & CStr(height) & ", ThicknessSide=Missing, InsideRadius(m)=" & CStr(radius) & ", DimSide=Missing, BRType=Missing, BRWidth=Missing, BRLength=Missing, CRType=Missing, NeutralFactor=" & CStr(neutral) & ", BnParamType=Missing, BendAngle(rad)=" & CStr(angle) & ", FlangeType=igFlangeFullEdge, OffsetType=igNone, OffsetValue=0]"
558: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
559: If method Is Nothing Then Throw New Exception("Installed Flanges.Add signature missing")
560: Dim parameters As System.Reflection.ParameterInfo() = method.GetParameters()
561: Dim expected As String() = {"pLocatedEdge", "FlangeSide", "FlangeLength", "ThicknessSide", "InsideRadius", "DimSide", "BRType", "BRWidth", "BRLength", "CRType", "NeutralFactor", "BnParamType", "BendAngle", "FlangeType", "OffsetType", "OffsetValue"}
562: If parameters.Length < expected.Length Then Throw New Exception("Installed Flanges.Add signature too short")
        For i As Integer = 0 To expected.Length - 1
564: If parameters(i).Name <> expected(i) Then Throw New Exception("Installed Flanges.Add parameter " & CStr(i + 1) & " is " & parameters(i).Name & "; expected " & expected(i))
        Next
566: If parameters(1).ParameterType.Name <> "FeaturePropertyConstants" OrElse parameters(2).ParameterType IsNot GetType(Double) Then Throw New Exception("Installed Flanges.Add side/length types differ from audited signature")
567: If height <= 0 Then Throw New Exception("FlangeLength must be positive metres")
568: Return Nothing
    End Function
    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
572: If side = 3 Then Return side
573: Dim normal(2) As Double
574: plane.GetNormal(normal)
575: If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
576: Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
578: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
584: Dim u, v As Double
585: profile.Convert3DCoordinate(x, y, z, u, v)
586: Return If(index = 0, u, v)
        Catch ex As Exception
588: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
595: Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
596: Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
598: Dim candidate As Object = doc.RefPlanes.Item(i)
599: Dim normal(2), root(2) As Double
600: candidate.GetNormal(normal)
601: candidate.GetRootPoint(root)
602: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
604: If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
605: Return matches(0)
        Catch ex As Exception
607: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
613: If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
614: Return matches(0)
        Catch ex As Exception
616: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
622: Dim matches As New List(Of Object)()
623: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
625: Dim face As Object = faces.Item(i)
626: Dim low(2), high(2) As Double
627: Dim points() As Double = {x, y, z}
628: face.GetRange(low, high)
629: Dim inside As Boolean = True
            For k As Integer = 0 To 2
631: If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
633: If inside Then
634: Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
636: Dim flags(0) As Integer
637: Dim onFace(0) As Boolean
638: face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
639: face.GetNormal(1, parameters, normal)
640: face.GetPointAtParam(1, parameters, evaluated)
641: face.GetParamOnFace(1, parameters, onFace)
642: Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
643: If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
646: Return Unique(matches, "face")
        Catch ex As Exception
648: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
654: Dim matches As New List(Of Object)()
655: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
657: Dim edge As Object = edges.Item(i)
658: Dim low(2), high(2) As Double
659: Dim point() As Double = {x, y, z}
660: edge.GetRange(low, high)
661: Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
663: If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
664: If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
666: If fits Then matches.Add(edge)
        Next
668: Return Unique(matches, "straight edge")
        Catch ex As Exception
670: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
676: Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
678: Dim p(2) As Double
679: vertex.GetPointData(p)
680: If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
682: Return Unique(matches, "vertex")
        Catch ex As Exception
684: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
689: Dim matches As New List(Of Object)()
690: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
692: Dim face As Object = faces.Item(i)
693: Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
695: If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
701: Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
707: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
708: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
709: Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
710: Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
711: If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
712: Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
714: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
720: Dim low(2), high(2) As Double
721: face.GetRange(low, high)
722: Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
724: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
730: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
731: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
732: If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
734: If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
736: Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
738: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private jointRecords As New List(Of Object)()
    Private Sub CheckJoint(ByVal relation As Object, ByVal kind As String, ByVal offset As Double, ByVal angle As Double, ByVal aligned As Boolean)
745: Dim status As Integer=CInt(relation.Status), detailed As Integer=CInt(relation.DetailedStatus)
746: Dim record As New Dictionary(Of String,Object) From {{"kind",kind},{"status",status},{"detailed_status",detailed}}
        jointRecords.Add(record)
748: Dim misses As New List(Of String)()
        CompareNumber(misses,"joint status",status,ApiConstant("Relation3dStatusConstants","igRelation3dStatusSolved"),0)
        CompareNumber(misses,"joint detailed status",detailed,ApiConstant("Relation3dDetailedStatusConstants","igRelation3dDetailedStatusSolved"),0)
751: Dim topology1 As Boolean=False,topology2 As Boolean=False
752: Dim element1 As Object=relation.GetElement1(topology1),element2 As Object=relation.GetElement2(topology2)
        record("references")=New Boolean(){element1 IsNot Nothing,element2 IsNot Nothing}
754: If element1 Is Nothing OrElse element2 Is Nothing OrElse relation.Occurrence1 Is Nothing OrElse relation.Occurrence2 Is Nothing Then misses.Add("joint must retain two occurrence geometry references")
755: If kind="planar" Then
            record("offset_mm")=CDbl(relation.Offset)*1000
            record("normals_aligned")=CBool(relation.NormalsAligned)
            CompareNumber(misses,"joint offset mm",record("offset_mm"),offset*1000,LengthTolerance)
759: If CBool(record("normals_aligned"))<>aligned Then misses.Add("joint normal alignment: measured " & CStr(record("normals_aligned")) & ", expected " & CStr(aligned))
        ElseIf kind="angular" Then
            record("angle_deg")=CDbl(relation.Angle)*180/Math.PI
            CompareNumber(misses,"joint angle deg",record("angle_deg"),angle*180/Math.PI,0.01)
        End If
764: If misses.Count>0 Then
765: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub
    Private Sub CheckAssembly(ByVal doc As Object, ByVal components As Integer, ByVal relations As Integer, ByVal joints As Integer)
771: Dim misses As New List(Of String)()
        CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
        CompareNumber(misses,"assembly relationships",doc.Relations3d.Count,relations,0)
        CompareNumber(misses,"assembly joints",jointRecords.Count,joints,0)
775: If misses.Count>0 Then
776: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub

    Private Function CurvedEdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal tx As Double, ByVal ty As Double, ByVal tz As Double) As Object
783: Dim matches As New List(Of Object)()
784: Dim edges As Object=model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(edges.Count)
786: Dim edge As Object=edges.Item(i)
787: If Not CBool(edge.IsClosed) Then Continue For
788: Dim points() As Double={x,y,z}, guess(0), deviations(0), parameters(0), evaluated(2), tangent(2) As Double
789: Dim flags(0) As Integer
            deviations(0)=0.0000001
791: edge.GetParamAtPoint(1,points,guess,deviations,parameters,flags)
792: edge.GetPointAtParam(1,parameters,evaluated)
793: edge.GetTangent(1,parameters,tangent)
794: Dim distance As Double=Math.Sqrt((evaluated(0)-x)^2+(evaluated(1)-y)^2+(evaluated(2)-z)^2)
795: Dim norm As Double=Math.Sqrt(tangent(0)^2+tangent(1)^2+tangent(2)^2)*Math.Sqrt(tx^2+ty^2+tz^2)
796: If flags(0)=0 AndAlso distance<0.0000001 AndAlso norm>0 AndAlso Math.Abs(tangent(0)*tx+tangent(1)*ty+tangent(2)*tz)/norm>0.999999 Then matches.Add(edge)
        Next
798: Return Unique(matches,"closed curved edge")
    End Function
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
801: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
803: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
806: BlankProperties(doc)
        doc.Save()
808: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
811: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
820: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
        Else
            stepName="Configurations.Add/Default"
            doc.Configurations.Add("Default")
            For Each occurrence As Object In occurrences
                occurrence.Visible=False
            Next
            stepName="Configurations.Add/View1"
            doc.Configurations.Add(name)
            stepName="Configurations.Apply"
            doc.Configurations.Apply(active)
            stepName="Configurations.Save"
            doc.Configurations.Save()
            For Each occurrence As Object In occurrences
834: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
840: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
841: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
842: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge Flanges.Add"
845: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
846: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
847: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
848: Dim feature As Object=InvokeFlange(model.Flanges,New Object(){edge,If(CStr(settings("direction"))="+Z",1,2),CDbl(settings("height"))/1000,m,radius,m,m,m,m,m,neutral,m,CDbl(settings("angle"))*Math.PI/180,134,44,0.0})
849: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Multi-edge flange Status=" & feature.Status)
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
851: Dim x1,y1,z1,x2,y2,z2 As Double
            feature.Range(x1,y1,z1,x2,y2,z2)
853: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
854: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
855: Dim width As Double=-1
856: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
857: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
860: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
861: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
868: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
869: Dim previous As Double=BodyVolume(doc)
870: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
871: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
873: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
874: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
875: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
876: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
881: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
882: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
883: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
884: Dim radius As Double,straight As Double,hemType As Integer
        Select Case kind
        Case "single"
            hemType=2:radius=gap/2
            straight=length-radius-thickness
        Case "double"
            hemType=3:radius=thickness/2:straight=4*thickness
        Case "teardrop"
            hemType=6:radius=1.5*thickness:straight=4*thickness
        Case "rolled"
            hemType=4:radius=1.5*thickness:straight=4*thickness
        Case Else
896: Throw New Exception("Unknown hem type " & kind)
        End Select
898: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
899: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
900: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
901: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
902: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
903: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
904: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
905: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
906: Return feature
    End Function

    Private Sub SetFlangeVariable(ByVal doc As Object, ByVal suffix As String, ByVal value As Double)
910: Dim variables As Object=doc.Variables.Query("*"),matches As New List(Of Object)()
        For i As Integer=1 To CInt(variables.Count)
912: Dim variable As Object=variables.Item(i)
913: If CStr(doc.Variables.GetName(variable)).EndsWith(suffix,StringComparison.OrdinalIgnoreCase) Then matches.Add(variable)
        Next
915: If matches.Count<>1 Then Throw New Exception("Flange parameter " & suffix & " expected one match; measured " & matches.Count)
916: Dim selected As Object=matches(0)
        selected.Value=value
918: If Math.Abs(CDbl(selected.Value)-value)>0.000000001 Then Throw New Exception("Flange parameter " & suffix & " did not retain " & value)
    End Sub
    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
921: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
923: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
925: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
927: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
929: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
930: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange dimensions"
934: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
935: Dim span As Double=high(0)-low(0)
936: If width>=0 Then SetFlangeVariable(doc,"_FlangeWidth",width)
        SetFlangeVariable(doc,"_FlangeOffset1",firstOffset)
938: If secondOffset>=0 Then SetFlangeVariable(doc,"_FlangeOffset2",secondOffset)
939: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
940: Dim actual() As Double=UpperFlangeBounds(model)
941: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then
            ' The kernel may reference the opposite end of the selected edge.
            SetFlangeVariable(doc,"_FlangeOffset1",If(width>=0,span-firstOffset-width,secondOffset))
944: If width<0 Then SetFlangeVariable(doc,"_FlangeOffset2",firstOffset)
            actual=UpperFlangeBounds(model)
        End If
947: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' Installed 2026 CE raises an intermittent E_FAIL when a good feature's Status is read right after an edit
        ' (S02f and S02g each failed there on different runs although the bounds and volume were right). Use the
        ' Status when it can be read; otherwise the exact bounds above and the volume acceptance are the gate.
951: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.Flanges.Item(model.Flanges.Count).Status)
                Exit For
            Catch ex As Exception
957: If ex.HResult <> -2147467259 Then Throw
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
962: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
966: Dim flat As Object=doc.FlatPatternModels.Add(model)
967: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
968: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
969: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
971: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
972: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
973: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
975: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
977: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
982: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
983: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
984: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
985: Dim lines(3) As Object
        For i As Integer=0 To 3
987: Dim j As Integer=(i+1) Mod 4
            lines(i)=profile.Lines2d.AddBy2Points(Coordinate(profile,points(i,0),points(i,1),0,0),Coordinate(profile,points(i,0),points(i,1),0,1),Coordinate(profile,points(j,0),points(j,1),0,0),Coordinate(profile,points(j,0),points(j,1),0,1))
        Next
        For i As Integer=0 To 3
            profile.Relations2d.AddKeypoint(lines(i),1,lines((i+1) Mod 4),0)
        Next
        profile.Relations2d.AddFix(lines(3))
        profile.Relations2d.AddHorizontal(lines(0))
        profile.Relations2d.AddVertical(lines(1))
        profile.Relations2d.AddHorizontal(lines(2))
        profile.Dimensions.Constraint=True
        stepName="width dimension formula"
999: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
1002: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
1003: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
1004: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
1006: Dim variables As Object=doc.Variables.Query("*")
1007: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
1009: Dim candidate As Object=variables.Item(i)
            Try
1011: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
1012: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
1013: candidate.Formula=expression
1014: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
1021: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
1022: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
1023: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
1027: If relief<>"default" Then
1028: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
1031: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
1033: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
1038: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
1040: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
1044: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
1046: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
1051: Dim parent As String = ""
1052: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
1058: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
1059: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
1063: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1070: Dim assigned As Object
1071: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1078: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1080: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1085: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1086: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1087: Return filename
        Catch ex As Exception
1089: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1097: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1100: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1108: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1112: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1114: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1118: Dim sets As Object = doc.Properties
1119: Dim summary As Object = doc.SummaryInfo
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
1134: If prop Is Nothing Then Continue For
                Try
1136: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1137: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
                Catch ex As Exception
                    ' Read-only or unnamed entries are left as they are.
                End Try
            Next
        Next
    End Sub

    ' Same acceptance tolerances as generated/freecad/gen.py; never adapted to results.
    Private Const LengthTolerance As Double = 0.01
    Private Const VolumeTolerance As Double = 0.0001
    Private Function MeasurePart(ByVal doc As Object) As Dictionary(Of String, Object)
1149: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
1150: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
1151: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
1152: Dim vertices As New SortedSet(Of String)()
        For i As Integer = 1 To CInt(doc.Models.Count)
1154: Dim body As Object = doc.Models.Item(i).Body
1155: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            volume += ExactVolume(body) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
1162: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
1171: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
1173: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
1175: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
1179: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
1183: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
1185: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
1190: If CInt(doc.FlatPatternModels.Count)>0 Then
1191: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
1193: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
1199: Dim baseId As String=Nothing
1200: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
1201: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
1202: If baseId Is Nothing Then Return
1203: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
1207: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
1208: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
1211: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
1214: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
1215: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
1219: If expected Is Nothing Then Return
1220: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
1221: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
1225: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
1226: If Not Directory.Exists(root) Then Return Nothing
1227: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
1230: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
1232: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
1236: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
1237: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
1239: Dim doc As Object = Nothing
1240: Dim misses As New List(Of String)()
1241: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
1243: stepName = "readback/open " & kind
1244: Dim target As String = Path.Combine(RunFolder, id & suffix)
1245: If suffix = ".step" Then
1246: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
1247: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
1251: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
1253: doc = app.Documents.Open(target)
                End If
1255: stepName = "readback/measure " & kind
1256: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
1259: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
1260: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
1263: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
1265: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
1266: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
1271: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
1275: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
1277: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
1282: Dim misses As New List(Of String)()
1283: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
1284: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
1291: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
1297: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
1299: If expected.ContainsKey("solidworks_sheet") Then
1300: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
1304: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
1308: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
1309: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
1317: Return misses
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
1321: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
1322: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
1323: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
1325: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
1329: Dim version As String = CStr(app.Version)
1330: Dim parts As String() = version.Split("."c)
1331: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
1332: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
1334: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
1335: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
1338: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
1345: Dim id As String = CStr(design("id"))
                currentRecipe=id
1347: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
1348: Dim nativeSuffix As String = CStr(design("suffix"))
1349: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
1350: Dim doc As Object = Nothing
                Try
1352: If CBool(design("scripted")) Then
1353: stepName = "Documents.Add"
1354: doc = app.Documents.Add(CStr(design("progid")))
1355: stepName = "ModelingMode"
1356: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
1357: stepName = "runtime interop"
                        InitializeInterop(app)
1359: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
1361: BlankProperties(doc)
1362: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
1364: BuildDesign(doc, id)
1365: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
1366: stepName = "measure/expect"
1367: If nativeSuffix <> ".asm" Then
1368: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
1369: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
1371: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
1374: If misses.Count > 0 Then
                                row("status") = "fail"
1376: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
1379: stepName = "privacy/native"
1380: BlankProperties(doc)
1381: stepName = "SaveAs/native"
1382: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
1383: stepName = "privacy/STEP"
1384: BlankProperties(doc)
1385: stepName = "SaveAs/STEP"
1386: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
1388: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
1389: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
1394: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
1398: Dim location As Integer = Erl()
1399: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1400: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
1402: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail","failed")
1403: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = errorText
                Finally
1406: If doc IsNot Nothing Then
                        Try
1408: stepName = "Close"
1409: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
1411: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
1417: If CStr(row("status")) = "ok" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
1421: Dim location As Integer = Erl()
1422: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1423: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
1429: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
1435: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
                                File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                                row("error") = CStr(row("error")) & "; " & errorText
                            End Try
                        Next
                        row("files") = New String() {}
                    End If
                    doc=Nothing
                    GC.Collect()
                    GC.WaitForPendingFinalizers()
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
1457: Dim arc6, axial18, axis12, axisline11, chamfer14, chamfer15, chamfer16, circle14, circle15, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, dimension15, dimension16, dimension21, dimension22, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge7, face10, face12, face13, face14, face15, face16, face20, face23, face7, face9, feature12, feature14, feature18, feature19, feature24, feature8, feature9, filename1, filename4, flange14, ground3, ground6, hem17, hole16, hole19, hole20, holedata15, holedata18, holedata19, line17, line18, line19, line20, line4, line5, line6, line7, line8, mirror27, mirror28, model, occurrence2, occurrence5, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane18, plane2, plane21, plane22, plane24, plane25, plane26, plane27, point13, point16, point17, profile12, profile13, profile14, profile15, profile16, profile3, profile4, ps11, ps12, ps13, ps14, ps15, ps2, ps3, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, thinwall13, validation10, validation14, validation16, validation17, validation18, validation23, validation6, validation7, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume20, volume21, volume23, volume24, volume25, volume28, volume29, volume7, volume8 As Object
1458: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array12, array13, array14, array15, array16, array17, array18, array19, array2, array20, array21, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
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
1497: validation10 = profile3.[End](12)
1498: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1499: stepName = "profile3.Visible"
1500: profile3.Visible = False
1501: stepName = "helpers.BodyVolume"
1502: volume11 = BodyVolume(doc)
1503: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1504: array1 = TypedArray("Profile", New Object() {profile3})
1505: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
1506: stepName = "helpers.CheckFeature"
1507: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1508: stepName = "model.ExtrudedProtrusions.Item"
1509: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
1511: stepName = "helpers.BasePlane"
1512: plane1 = BasePlane(doc, "XY")
1513: stepName = "doc.ProfileSets.Add"
1514: ps2 = doc.ProfileSets.Add()
1515: stepName = "ps2.Profiles.Add"
1516: profile3 = ps2.Profiles.Add(plane1)
1517: stepName = "profile3.Lines2d.AddBy2Points"
1518: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1519: stepName = "profile3.Lines2d.AddBy2Points"
1520: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1521: stepName = "profile3.Lines2d.AddBy2Points"
1522: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1523: stepName = "profile3.Lines2d.AddBy2Points"
1524: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1525: stepName = "profile3.Relations2d.AddKeypoint"
1526: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1527: stepName = "profile3.Relations2d.AddKeypoint"
1528: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1529: stepName = "profile3.Relations2d.AddKeypoint"
1530: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1531: stepName = "profile3.Relations2d.AddKeypoint"
1532: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1533: stepName = "profile3.Relations2d.AddFix"
1534: profile3.Relations2d.AddFix(line4)
1535: stepName = "profile3.Relations2d.AddFix"
1536: profile3.Relations2d.AddFix(line6)
1537: stepName = "profile3.Dimensions.Constraint"
1538: profile3.Dimensions.Constraint = False
1539: stepName = "profile3.Dimensions.AddLength"
1540: dimension8 = profile3.Dimensions.AddLength(line4)
1541: stepName = "profile3.Dimensions.AddLength"
1542: dimension9 = profile3.Dimensions.AddLength(line5)
1543: stepName = "profile3.End"
1544: validation10 = profile3.[End](12)
1545: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1546: stepName = "profile3.Visible"
1547: profile3.Visible = False
1548: stepName = "helpers.BodyVolume"
1549: volume11 = BodyVolume(doc)
1550: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1551: array2 = TypedArray("Profile", New Object() {profile3})
1552: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
1553: stepName = "helpers.CheckFeature"
1554: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1555: stepName = "model.ExtrudedProtrusions.Item"
1556: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
1558: stepName = "helpers.BasePlane"
1559: plane1 = BasePlane(doc, "XZ")
1560: stepName = "doc.ProfileSets.Add"
1561: ps2 = doc.ProfileSets.Add()
1562: stepName = "ps2.Profiles.Add"
1563: profile3 = ps2.Profiles.Add(plane1)
1564: stepName = "profile3.Lines2d.AddBy2Points"
1565: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1566: stepName = "profile3.Lines2d.AddBy2Points"
1567: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1568: stepName = "profile3.Lines2d.AddBy2Points"
1569: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1570: stepName = "profile3.Lines2d.AddBy2Points"
1571: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
1572: stepName = "profile3.Relations2d.AddKeypoint"
1573: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1574: stepName = "profile3.Relations2d.AddKeypoint"
1575: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1576: stepName = "profile3.Relations2d.AddKeypoint"
1577: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1578: stepName = "profile3.Relations2d.AddKeypoint"
1579: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1580: stepName = "profile3.Relations2d.AddFix"
1581: profile3.Relations2d.AddFix(line4)
1582: stepName = "profile3.Relations2d.AddFix"
1583: profile3.Relations2d.AddFix(line6)
1584: stepName = "profile3.Dimensions.Constraint"
1585: profile3.Dimensions.Constraint = False
1586: stepName = "profile3.Dimensions.AddLength"
1587: dimension8 = profile3.Dimensions.AddLength(line4)
1588: stepName = "profile3.Dimensions.AddLength"
1589: dimension9 = profile3.Dimensions.AddLength(line5)
1590: stepName = "profile3.End"
1591: validation10 = profile3.[End](12)
1592: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1593: stepName = "profile3.Visible"
1594: profile3.Visible = False
1595: stepName = "profile3.Lines2d.AddBy2Points"
1596: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1597: stepName = "profile3.SetAxisOfRevolution"
1598: axis12 = profile3.SetAxisOfRevolution(axisline11)
1599: stepName = "helpers.BodyVolume"
1600: volume13 = BodyVolume(doc)
1601: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1602: array3 = TypedArray("Profile", New Object() {profile3})
1603: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
1604: stepName = "helpers.CheckFeature"
1605: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1606: stepName = "model.RevolvedProtrusions.Item"
1607: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
1609: stepName = "helpers.BasePlane"
1610: plane1 = BasePlane(doc, "XZ")
1611: stepName = "doc.ProfileSets.Add"
1612: ps2 = doc.ProfileSets.Add()
1613: stepName = "ps2.Profiles.Add"
1614: profile3 = ps2.Profiles.Add(plane1)
1615: stepName = "profile3.Lines2d.AddBy2Points"
1616: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1617: stepName = "profile3.Lines2d.AddBy2Points"
1618: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1619: stepName = "profile3.Lines2d.AddBy2Points"
1620: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1621: stepName = "profile3.Lines2d.AddBy2Points"
1622: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
1623: stepName = "profile3.Relations2d.AddKeypoint"
1624: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1625: stepName = "profile3.Relations2d.AddKeypoint"
1626: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1627: stepName = "profile3.Relations2d.AddKeypoint"
1628: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1629: stepName = "profile3.Relations2d.AddKeypoint"
1630: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1631: stepName = "profile3.Relations2d.AddFix"
1632: profile3.Relations2d.AddFix(line4)
1633: stepName = "profile3.Relations2d.AddFix"
1634: profile3.Relations2d.AddFix(line6)
1635: stepName = "profile3.Dimensions.Constraint"
1636: profile3.Dimensions.Constraint = False
1637: stepName = "profile3.Dimensions.AddLength"
1638: dimension8 = profile3.Dimensions.AddLength(line4)
1639: stepName = "profile3.Dimensions.AddLength"
1640: dimension9 = profile3.Dimensions.AddLength(line5)
1641: stepName = "profile3.End"
1642: validation10 = profile3.[End](12)
1643: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1644: stepName = "profile3.Visible"
1645: profile3.Visible = False
1646: stepName = "profile3.Lines2d.AddBy2Points"
1647: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1648: stepName = "profile3.SetAxisOfRevolution"
1649: axis12 = profile3.SetAxisOfRevolution(axisline11)
1650: stepName = "helpers.BodyVolume"
1651: volume13 = BodyVolume(doc)
1652: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1653: array4 = TypedArray("Profile", New Object() {profile3})
1654: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
1655: stepName = "helpers.CheckFeature"
1656: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1657: stepName = "model.RevolvedProtrusions.Item"
1658: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
1660: stepName = "helpers.BasePlane"
1661: plane1 = BasePlane(doc, "XY")
1662: stepName = "doc.ProfileSets.Add"
1663: ps2 = doc.ProfileSets.Add()
1664: stepName = "ps2.Profiles.Add"
1665: profile3 = ps2.Profiles.Add(plane1)
1666: stepName = "profile3.Lines2d.AddBy2Points"
1667: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1668: stepName = "profile3.Lines2d.AddBy2Points"
1669: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1670: stepName = "profile3.Lines2d.AddBy2Points"
1671: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1672: stepName = "profile3.Lines2d.AddBy2Points"
1673: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1674: stepName = "profile3.Relations2d.AddKeypoint"
1675: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1676: stepName = "profile3.Relations2d.AddKeypoint"
1677: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1678: stepName = "profile3.Relations2d.AddKeypoint"
1679: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1680: stepName = "profile3.Relations2d.AddKeypoint"
1681: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1682: stepName = "profile3.Relations2d.AddFix"
1683: profile3.Relations2d.AddFix(line4)
1684: stepName = "profile3.Relations2d.AddFix"
1685: profile3.Relations2d.AddFix(line6)
1686: stepName = "profile3.Dimensions.Constraint"
1687: profile3.Dimensions.Constraint = False
1688: stepName = "profile3.Dimensions.AddLength"
1689: dimension8 = profile3.Dimensions.AddLength(line4)
1690: stepName = "profile3.Dimensions.AddLength"
1691: dimension9 = profile3.Dimensions.AddLength(line5)
1692: stepName = "profile3.End"
1693: validation10 = profile3.[End](12)
1694: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1695: stepName = "profile3.Visible"
1696: profile3.Visible = False
1697: stepName = "helpers.BodyVolume"
1698: volume11 = BodyVolume(doc)
1699: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1700: array5 = TypedArray("Profile", New Object() {profile3})
1701: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
1702: stepName = "helpers.CheckFeature"
1703: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1704: stepName = "model.ExtrudedProtrusions.Item"
1705: feature12 = model.ExtrudedProtrusions.Item(1)
1706: stepName = "helpers.FaceAt"
1707: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1708: stepName = "doc.RefPlanes.AddParallelByDistance"
1709: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1710: stepName = "doc.ProfileSets.Add"
1711: ps15 = doc.ProfileSets.Add()
1712: stepName = "ps15.Profiles.Add"
1713: profile16 = ps15.Profiles.Add(plane14)
1714: stepName = "profile16.Holes2d.Add"
1715: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1716: stepName = "profile16.End"
1717: validation18 = profile16.[End](1)
1718: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1719: stepName = "profile16.Visible"
1720: profile16.Visible = False
1721: stepName = "doc.HoleDataCollection.Add"
1722: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
1723: stepName = "helpers.BodyVolume"
1724: volume21 = BodyVolume(doc)
1725: stepName = "model.Holes.AddThroughAll"
1726: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1727: stepName = "helpers.CheckFeature"
1728: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
1730: stepName = "helpers.BasePlane"
1731: plane1 = BasePlane(doc, "XY")
1732: stepName = "doc.ProfileSets.Add"
1733: ps2 = doc.ProfileSets.Add()
1734: stepName = "ps2.Profiles.Add"
1735: profile3 = ps2.Profiles.Add(plane1)
1736: stepName = "profile3.Lines2d.AddBy2Points"
1737: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1738: stepName = "profile3.Lines2d.AddBy2Points"
1739: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1740: stepName = "profile3.Lines2d.AddBy2Points"
1741: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1742: stepName = "profile3.Lines2d.AddBy2Points"
1743: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1744: stepName = "profile3.Relations2d.AddKeypoint"
1745: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1746: stepName = "profile3.Relations2d.AddKeypoint"
1747: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1748: stepName = "profile3.Relations2d.AddKeypoint"
1749: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1750: stepName = "profile3.Relations2d.AddKeypoint"
1751: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1752: stepName = "profile3.Relations2d.AddFix"
1753: profile3.Relations2d.AddFix(line4)
1754: stepName = "profile3.Relations2d.AddFix"
1755: profile3.Relations2d.AddFix(line6)
1756: stepName = "profile3.Dimensions.Constraint"
1757: profile3.Dimensions.Constraint = False
1758: stepName = "profile3.Dimensions.AddLength"
1759: dimension8 = profile3.Dimensions.AddLength(line4)
1760: stepName = "profile3.Dimensions.AddLength"
1761: dimension9 = profile3.Dimensions.AddLength(line5)
1762: stepName = "profile3.End"
1763: validation10 = profile3.[End](12)
1764: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1765: stepName = "profile3.Visible"
1766: profile3.Visible = False
1767: stepName = "helpers.BodyVolume"
1768: volume11 = BodyVolume(doc)
1769: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1770: array6 = TypedArray("Profile", New Object() {profile3})
1771: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
1772: stepName = "helpers.CheckFeature"
1773: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1774: stepName = "model.ExtrudedProtrusions.Item"
1775: feature12 = model.ExtrudedProtrusions.Item(1)
1776: stepName = "helpers.FaceAt"
1777: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1778: stepName = "doc.RefPlanes.AddParallelByDistance"
1779: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1780: stepName = "doc.ProfileSets.Add"
1781: ps15 = doc.ProfileSets.Add()
1782: stepName = "ps15.Profiles.Add"
1783: profile16 = ps15.Profiles.Add(plane14)
1784: stepName = "profile16.Holes2d.Add"
1785: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1786: stepName = "profile16.End"
1787: validation18 = profile16.[End](1)
1788: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1789: stepName = "profile16.Visible"
1790: profile16.Visible = False
1791: stepName = "doc.HoleDataCollection.Add"
1792: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
1793: stepName = "helpers.BodyVolume"
1794: volume21 = BodyVolume(doc)
1795: stepName = "model.Holes.AddThroughAll"
1796: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1797: stepName = "helpers.CheckFeature"
1798: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
1800: stepName = "helpers.BasePlane"
1801: plane1 = BasePlane(doc, "XY")
1802: stepName = "doc.ProfileSets.Add"
1803: ps2 = doc.ProfileSets.Add()
1804: stepName = "ps2.Profiles.Add"
1805: profile3 = ps2.Profiles.Add(plane1)
1806: stepName = "profile3.Lines2d.AddBy2Points"
1807: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1808: stepName = "profile3.Lines2d.AddBy2Points"
1809: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1810: stepName = "profile3.Lines2d.AddBy2Points"
1811: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1812: stepName = "profile3.Lines2d.AddBy2Points"
1813: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1814: stepName = "profile3.Relations2d.AddKeypoint"
1815: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1816: stepName = "profile3.Relations2d.AddKeypoint"
1817: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1818: stepName = "profile3.Relations2d.AddKeypoint"
1819: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1820: stepName = "profile3.Relations2d.AddKeypoint"
1821: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1822: stepName = "profile3.Relations2d.AddFix"
1823: profile3.Relations2d.AddFix(line4)
1824: stepName = "profile3.Relations2d.AddFix"
1825: profile3.Relations2d.AddFix(line6)
1826: stepName = "profile3.Dimensions.Constraint"
1827: profile3.Dimensions.Constraint = False
1828: stepName = "profile3.Dimensions.AddLength"
1829: dimension8 = profile3.Dimensions.AddLength(line4)
1830: stepName = "profile3.Dimensions.AddLength"
1831: dimension9 = profile3.Dimensions.AddLength(line5)
1832: stepName = "profile3.End"
1833: validation10 = profile3.[End](12)
1834: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1835: stepName = "profile3.Visible"
1836: profile3.Visible = False
1837: stepName = "helpers.BodyVolume"
1838: volume11 = BodyVolume(doc)
1839: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1840: array7 = TypedArray("Profile", New Object() {profile3})
1841: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
1842: stepName = "helpers.CheckFeature"
1843: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1844: stepName = "model.ExtrudedProtrusions.Item"
1845: feature12 = model.ExtrudedProtrusions.Item(1)
1846: stepName = "helpers.EdgeAt"
1847: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1848: stepName = "helpers.BodyVolume"
1849: volume15 = BodyVolume(doc)
1850: stepName = "model.Rounds.Add"
1851: array8 = TypedArray("Edge", New Object() {edge13})
1852: array9 = TypedArray("Double", New Object() {0.002})
1853: round14 = model.Rounds.Add(1, array8, array9)
1854: stepName = "helpers.CheckFeature"
1855: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
1857: stepName = "helpers.BasePlane"
1858: plane1 = BasePlane(doc, "XY")
1859: stepName = "doc.ProfileSets.Add"
1860: ps2 = doc.ProfileSets.Add()
1861: stepName = "ps2.Profiles.Add"
1862: profile3 = ps2.Profiles.Add(plane1)
1863: stepName = "profile3.Lines2d.AddBy2Points"
1864: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1865: stepName = "profile3.Lines2d.AddBy2Points"
1866: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1867: stepName = "profile3.Lines2d.AddBy2Points"
1868: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1869: stepName = "profile3.Lines2d.AddBy2Points"
1870: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1871: stepName = "profile3.Relations2d.AddKeypoint"
1872: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1873: stepName = "profile3.Relations2d.AddKeypoint"
1874: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1875: stepName = "profile3.Relations2d.AddKeypoint"
1876: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1877: stepName = "profile3.Relations2d.AddKeypoint"
1878: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1879: stepName = "profile3.Relations2d.AddFix"
1880: profile3.Relations2d.AddFix(line4)
1881: stepName = "profile3.Relations2d.AddFix"
1882: profile3.Relations2d.AddFix(line6)
1883: stepName = "profile3.Dimensions.Constraint"
1884: profile3.Dimensions.Constraint = False
1885: stepName = "profile3.Dimensions.AddLength"
1886: dimension8 = profile3.Dimensions.AddLength(line4)
1887: stepName = "profile3.Dimensions.AddLength"
1888: dimension9 = profile3.Dimensions.AddLength(line5)
1889: stepName = "profile3.End"
1890: validation10 = profile3.[End](12)
1891: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1892: stepName = "profile3.Visible"
1893: profile3.Visible = False
1894: stepName = "helpers.BodyVolume"
1895: volume11 = BodyVolume(doc)
1896: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1897: array10 = TypedArray("Profile", New Object() {profile3})
1898: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
1899: stepName = "helpers.CheckFeature"
1900: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1901: stepName = "model.ExtrudedProtrusions.Item"
1902: feature12 = model.ExtrudedProtrusions.Item(1)
1903: stepName = "helpers.EdgeAt"
1904: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1905: stepName = "helpers.BodyVolume"
1906: volume15 = BodyVolume(doc)
1907: stepName = "model.Rounds.Add"
1908: array11 = TypedArray("Edge", New Object() {edge13})
1909: array12 = TypedArray("Double", New Object() {0.003})
1910: round14 = model.Rounds.Add(1, array11, array12)
1911: stepName = "helpers.CheckFeature"
1912: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
1914: stepName = "helpers.BasePlane"
1915: plane1 = BasePlane(doc, "XY")
1916: stepName = "doc.ProfileSets.Add"
1917: ps2 = doc.ProfileSets.Add()
1918: stepName = "ps2.Profiles.Add"
1919: profile3 = ps2.Profiles.Add(plane1)
1920: stepName = "profile3.Lines2d.AddBy2Points"
1921: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1922: stepName = "profile3.Lines2d.AddBy2Points"
1923: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1924: stepName = "profile3.Lines2d.AddBy2Points"
1925: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1926: stepName = "profile3.Lines2d.AddBy2Points"
1927: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1928: stepName = "profile3.Relations2d.AddKeypoint"
1929: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1930: stepName = "profile3.Relations2d.AddKeypoint"
1931: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1932: stepName = "profile3.Relations2d.AddKeypoint"
1933: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1934: stepName = "profile3.Relations2d.AddKeypoint"
1935: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1936: stepName = "profile3.Relations2d.AddFix"
1937: profile3.Relations2d.AddFix(line4)
1938: stepName = "profile3.Relations2d.AddFix"
1939: profile3.Relations2d.AddFix(line6)
1940: stepName = "profile3.Dimensions.Constraint"
1941: profile3.Dimensions.Constraint = False
1942: stepName = "profile3.Dimensions.AddLength"
1943: dimension8 = profile3.Dimensions.AddLength(line4)
1944: stepName = "profile3.Dimensions.AddLength"
1945: dimension9 = profile3.Dimensions.AddLength(line5)
1946: stepName = "profile3.End"
1947: validation10 = profile3.[End](12)
1948: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1949: stepName = "profile3.Visible"
1950: profile3.Visible = False
1951: stepName = "helpers.BodyVolume"
1952: volume11 = BodyVolume(doc)
1953: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1954: array13 = TypedArray("Profile", New Object() {profile3})
1955: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
1956: stepName = "helpers.CheckFeature"
1957: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1958: stepName = "model.ExtrudedProtrusions.Item"
1959: feature12 = model.ExtrudedProtrusions.Item(1)
1960: stepName = "helpers.EdgeAt"
1961: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1962: stepName = "helpers.EdgeAt"
1963: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
1964: stepName = "helpers.BodyVolume"
1965: volume16 = BodyVolume(doc)
1966: stepName = "model.Rounds.Add"
1967: array14 = TypedArray("Edge", New Object() {edge13, edge14})
1968: array15 = TypedArray("Double", New Object() {0.002, 0.002})
1969: round15 = model.Rounds.Add(2, array14, array15)
1970: stepName = "helpers.CheckFeature"
1971: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
1973: stepName = "helpers.BasePlane"
1974: plane1 = BasePlane(doc, "XY")
1975: stepName = "doc.ProfileSets.Add"
1976: ps2 = doc.ProfileSets.Add()
1977: stepName = "ps2.Profiles.Add"
1978: profile3 = ps2.Profiles.Add(plane1)
1979: stepName = "profile3.Lines2d.AddBy2Points"
1980: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1981: stepName = "profile3.Lines2d.AddBy2Points"
1982: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1983: stepName = "profile3.Lines2d.AddBy2Points"
1984: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1985: stepName = "profile3.Lines2d.AddBy2Points"
1986: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1987: stepName = "profile3.Relations2d.AddKeypoint"
1988: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1989: stepName = "profile3.Relations2d.AddKeypoint"
1990: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1991: stepName = "profile3.Relations2d.AddKeypoint"
1992: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1993: stepName = "profile3.Relations2d.AddKeypoint"
1994: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1995: stepName = "profile3.Relations2d.AddFix"
1996: profile3.Relations2d.AddFix(line4)
1997: stepName = "profile3.Relations2d.AddFix"
1998: profile3.Relations2d.AddFix(line6)
1999: stepName = "profile3.Dimensions.Constraint"
2000: profile3.Dimensions.Constraint = False
2001: stepName = "profile3.Dimensions.AddLength"
2002: dimension8 = profile3.Dimensions.AddLength(line4)
2003: stepName = "profile3.Dimensions.AddLength"
2004: dimension9 = profile3.Dimensions.AddLength(line5)
2005: stepName = "profile3.End"
2006: validation10 = profile3.[End](12)
2007: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2008: stepName = "profile3.Visible"
2009: profile3.Visible = False
2010: stepName = "helpers.BodyVolume"
2011: volume11 = BodyVolume(doc)
2012: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2013: array16 = TypedArray("Profile", New Object() {profile3})
2014: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
2015: stepName = "helpers.CheckFeature"
2016: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2017: stepName = "model.ExtrudedProtrusions.Item"
2018: feature12 = model.ExtrudedProtrusions.Item(1)
2019: stepName = "helpers.EdgeAt"
2020: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2021: stepName = "helpers.VertexAt"
2022: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2023: stepName = "helpers.VertexAt"
2024: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2025: stepName = "helpers.BodyVolume"
2026: volume17 = BodyVolume(doc)
2027: stepName = "model.Rounds.AddVariable"
2028: array17 = TypedArray("Edge", New Object() {edge13})
2029: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2030: array19 = TypedArray("Double", New Object() {0.001, 0.003})
2031: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
2032: stepName = "helpers.CheckFeature"
2033: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
2035: stepName = "helpers.BasePlane"
2036: plane1 = BasePlane(doc, "XY")
2037: stepName = "doc.ProfileSets.Add"
2038: ps2 = doc.ProfileSets.Add()
2039: stepName = "ps2.Profiles.Add"
2040: profile3 = ps2.Profiles.Add(plane1)
2041: stepName = "profile3.Lines2d.AddBy2Points"
2042: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2043: stepName = "profile3.Lines2d.AddBy2Points"
2044: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2045: stepName = "profile3.Lines2d.AddBy2Points"
2046: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2047: stepName = "profile3.Lines2d.AddBy2Points"
2048: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2049: stepName = "profile3.Relations2d.AddKeypoint"
2050: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2051: stepName = "profile3.Relations2d.AddKeypoint"
2052: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2053: stepName = "profile3.Relations2d.AddKeypoint"
2054: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2055: stepName = "profile3.Relations2d.AddKeypoint"
2056: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2057: stepName = "profile3.Relations2d.AddFix"
2058: profile3.Relations2d.AddFix(line4)
2059: stepName = "profile3.Relations2d.AddFix"
2060: profile3.Relations2d.AddFix(line6)
2061: stepName = "profile3.Dimensions.Constraint"
2062: profile3.Dimensions.Constraint = False
2063: stepName = "profile3.Dimensions.AddLength"
2064: dimension8 = profile3.Dimensions.AddLength(line4)
2065: stepName = "profile3.Dimensions.AddLength"
2066: dimension9 = profile3.Dimensions.AddLength(line5)
2067: stepName = "profile3.End"
2068: validation10 = profile3.[End](12)
2069: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2070: stepName = "profile3.Visible"
2071: profile3.Visible = False
2072: stepName = "helpers.BodyVolume"
2073: volume11 = BodyVolume(doc)
2074: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2075: array20 = TypedArray("Profile", New Object() {profile3})
2076: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
2077: stepName = "helpers.CheckFeature"
2078: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2079: stepName = "model.ExtrudedProtrusions.Item"
2080: feature12 = model.ExtrudedProtrusions.Item(1)
2081: stepName = "helpers.EdgeAt"
2082: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2083: stepName = "helpers.VertexAt"
2084: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2085: stepName = "helpers.VertexAt"
2086: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2087: stepName = "helpers.BodyVolume"
2088: volume17 = BodyVolume(doc)
2089: stepName = "model.Rounds.AddVariable"
2090: array21 = TypedArray("Edge", New Object() {edge13})
2091: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2092: array23 = TypedArray("Double", New Object() {0.003, 0.001})
2093: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
2094: stepName = "helpers.CheckFeature"
2095: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
2097: stepName = "helpers.BasePlane"
2098: plane1 = BasePlane(doc, "XY")
2099: stepName = "doc.ProfileSets.Add"
2100: ps2 = doc.ProfileSets.Add()
2101: stepName = "ps2.Profiles.Add"
2102: profile3 = ps2.Profiles.Add(plane1)
2103: stepName = "profile3.Lines2d.AddBy2Points"
2104: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2105: stepName = "profile3.Lines2d.AddBy2Points"
2106: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2107: stepName = "profile3.Lines2d.AddBy2Points"
2108: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2109: stepName = "profile3.Lines2d.AddBy2Points"
2110: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2111: stepName = "profile3.Relations2d.AddKeypoint"
2112: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2113: stepName = "profile3.Relations2d.AddKeypoint"
2114: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2115: stepName = "profile3.Relations2d.AddKeypoint"
2116: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2117: stepName = "profile3.Relations2d.AddKeypoint"
2118: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2119: stepName = "profile3.Relations2d.AddFix"
2120: profile3.Relations2d.AddFix(line4)
2121: stepName = "profile3.Relations2d.AddFix"
2122: profile3.Relations2d.AddFix(line6)
2123: stepName = "profile3.Dimensions.Constraint"
2124: profile3.Dimensions.Constraint = False
2125: stepName = "profile3.Dimensions.AddLength"
2126: dimension8 = profile3.Dimensions.AddLength(line4)
2127: stepName = "profile3.Dimensions.AddLength"
2128: dimension9 = profile3.Dimensions.AddLength(line5)
2129: stepName = "profile3.End"
2130: validation10 = profile3.[End](12)
2131: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2132: stepName = "profile3.Visible"
2133: profile3.Visible = False
2134: stepName = "helpers.BodyVolume"
2135: volume11 = BodyVolume(doc)
2136: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2137: array24 = TypedArray("Profile", New Object() {profile3})
2138: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
2139: stepName = "helpers.CheckFeature"
2140: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2141: stepName = "model.ExtrudedProtrusions.Item"
2142: feature12 = model.ExtrudedProtrusions.Item(1)
2143: stepName = "helpers.EdgeAt"
2144: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2145: stepName = "helpers.BodyVolume"
2146: volume15 = BodyVolume(doc)
2147: stepName = "model.Chamfers.AddEqualSetback"
2148: array25 = TypedArray("Edge", New Object() {edge13})
2149: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
2150: stepName = "helpers.CheckFeature"
2151: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
2153: stepName = "helpers.BasePlane"
2154: plane1 = BasePlane(doc, "XY")
2155: stepName = "doc.ProfileSets.Add"
2156: ps2 = doc.ProfileSets.Add()
2157: stepName = "ps2.Profiles.Add"
2158: profile3 = ps2.Profiles.Add(plane1)
2159: stepName = "profile3.Lines2d.AddBy2Points"
2160: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2161: stepName = "profile3.Lines2d.AddBy2Points"
2162: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2163: stepName = "profile3.Lines2d.AddBy2Points"
2164: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2165: stepName = "profile3.Lines2d.AddBy2Points"
2166: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2167: stepName = "profile3.Relations2d.AddKeypoint"
2168: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2169: stepName = "profile3.Relations2d.AddKeypoint"
2170: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2171: stepName = "profile3.Relations2d.AddKeypoint"
2172: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2173: stepName = "profile3.Relations2d.AddKeypoint"
2174: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2175: stepName = "profile3.Relations2d.AddFix"
2176: profile3.Relations2d.AddFix(line4)
2177: stepName = "profile3.Relations2d.AddFix"
2178: profile3.Relations2d.AddFix(line6)
2179: stepName = "profile3.Dimensions.Constraint"
2180: profile3.Dimensions.Constraint = False
2181: stepName = "profile3.Dimensions.AddLength"
2182: dimension8 = profile3.Dimensions.AddLength(line4)
2183: stepName = "profile3.Dimensions.AddLength"
2184: dimension9 = profile3.Dimensions.AddLength(line5)
2185: stepName = "profile3.End"
2186: validation10 = profile3.[End](12)
2187: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2188: stepName = "profile3.Visible"
2189: profile3.Visible = False
2190: stepName = "helpers.BodyVolume"
2191: volume11 = BodyVolume(doc)
2192: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2193: array26 = TypedArray("Profile", New Object() {profile3})
2194: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
2195: stepName = "helpers.CheckFeature"
2196: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2197: stepName = "model.ExtrudedProtrusions.Item"
2198: feature12 = model.ExtrudedProtrusions.Item(1)
2199: stepName = "helpers.EdgeAt"
2200: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2201: stepName = "helpers.BodyVolume"
2202: volume15 = BodyVolume(doc)
2203: stepName = "model.Chamfers.AddEqualSetback"
2204: array27 = TypedArray("Edge", New Object() {edge13})
2205: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
2206: stepName = "helpers.CheckFeature"
2207: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
2209: stepName = "helpers.BasePlane"
2210: plane1 = BasePlane(doc, "XY")
2211: stepName = "doc.ProfileSets.Add"
2212: ps2 = doc.ProfileSets.Add()
2213: stepName = "ps2.Profiles.Add"
2214: profile3 = ps2.Profiles.Add(plane1)
2215: stepName = "profile3.Lines2d.AddBy2Points"
2216: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2217: stepName = "profile3.Lines2d.AddBy2Points"
2218: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2219: stepName = "profile3.Lines2d.AddBy2Points"
2220: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2221: stepName = "profile3.Lines2d.AddBy2Points"
2222: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2223: stepName = "profile3.Relations2d.AddKeypoint"
2224: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2225: stepName = "profile3.Relations2d.AddKeypoint"
2226: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2227: stepName = "profile3.Relations2d.AddKeypoint"
2228: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2229: stepName = "profile3.Relations2d.AddKeypoint"
2230: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2231: stepName = "profile3.Relations2d.AddFix"
2232: profile3.Relations2d.AddFix(line4)
2233: stepName = "profile3.Relations2d.AddFix"
2234: profile3.Relations2d.AddFix(line6)
2235: stepName = "profile3.Dimensions.Constraint"
2236: profile3.Dimensions.Constraint = False
2237: stepName = "profile3.Dimensions.AddLength"
2238: dimension8 = profile3.Dimensions.AddLength(line4)
2239: stepName = "profile3.Dimensions.AddLength"
2240: dimension9 = profile3.Dimensions.AddLength(line5)
2241: stepName = "profile3.End"
2242: validation10 = profile3.[End](12)
2243: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2244: stepName = "profile3.Visible"
2245: profile3.Visible = False
2246: stepName = "helpers.BodyVolume"
2247: volume11 = BodyVolume(doc)
2248: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2249: array28 = TypedArray("Profile", New Object() {profile3})
2250: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
2251: stepName = "helpers.CheckFeature"
2252: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2253: stepName = "model.ExtrudedProtrusions.Item"
2254: feature12 = model.ExtrudedProtrusions.Item(1)
2255: stepName = "helpers.EdgeAt"
2256: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2257: stepName = "helpers.ChamferFace"
2258: face14 = ChamferFace(model, edge13, False)
2259: stepName = "helpers.BodyVolume"
2260: volume16 = BodyVolume(doc)
2261: stepName = "model.Chamfers.AddUnequalSetback"
2262: array29 = TypedArray("Edge", New Object() {edge13})
2263: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
2264: stepName = "helpers.CheckFeature"
2265: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
2267: stepName = "helpers.BasePlane"
2268: plane1 = BasePlane(doc, "XY")
2269: stepName = "doc.ProfileSets.Add"
2270: ps2 = doc.ProfileSets.Add()
2271: stepName = "ps2.Profiles.Add"
2272: profile3 = ps2.Profiles.Add(plane1)
2273: stepName = "profile3.Lines2d.AddBy2Points"
2274: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2275: stepName = "profile3.Lines2d.AddBy2Points"
2276: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2277: stepName = "profile3.Lines2d.AddBy2Points"
2278: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2279: stepName = "profile3.Lines2d.AddBy2Points"
2280: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2281: stepName = "profile3.Relations2d.AddKeypoint"
2282: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2283: stepName = "profile3.Relations2d.AddKeypoint"
2284: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2285: stepName = "profile3.Relations2d.AddKeypoint"
2286: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2287: stepName = "profile3.Relations2d.AddKeypoint"
2288: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2289: stepName = "profile3.Relations2d.AddFix"
2290: profile3.Relations2d.AddFix(line4)
2291: stepName = "profile3.Relations2d.AddFix"
2292: profile3.Relations2d.AddFix(line6)
2293: stepName = "profile3.Dimensions.Constraint"
2294: profile3.Dimensions.Constraint = False
2295: stepName = "profile3.Dimensions.AddLength"
2296: dimension8 = profile3.Dimensions.AddLength(line4)
2297: stepName = "profile3.Dimensions.AddLength"
2298: dimension9 = profile3.Dimensions.AddLength(line5)
2299: stepName = "profile3.End"
2300: validation10 = profile3.[End](12)
2301: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2302: stepName = "profile3.Visible"
2303: profile3.Visible = False
2304: stepName = "helpers.BodyVolume"
2305: volume11 = BodyVolume(doc)
2306: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2307: array30 = TypedArray("Profile", New Object() {profile3})
2308: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
2309: stepName = "helpers.CheckFeature"
2310: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2311: stepName = "model.ExtrudedProtrusions.Item"
2312: feature12 = model.ExtrudedProtrusions.Item(1)
2313: stepName = "helpers.EdgeAt"
2314: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2315: stepName = "helpers.ChamferFace"
2316: face14 = ChamferFace(model, edge13, True)
2317: stepName = "helpers.BodyVolume"
2318: volume16 = BodyVolume(doc)
2319: stepName = "model.Chamfers.AddUnequalSetback"
2320: array31 = TypedArray("Edge", New Object() {edge13})
2321: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
2322: stepName = "helpers.CheckFeature"
2323: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
2325: stepName = "helpers.BasePlane"
2326: plane1 = BasePlane(doc, "XY")
2327: stepName = "doc.ProfileSets.Add"
2328: ps2 = doc.ProfileSets.Add()
2329: stepName = "ps2.Profiles.Add"
2330: profile3 = ps2.Profiles.Add(plane1)
2331: stepName = "profile3.Lines2d.AddBy2Points"
2332: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2333: stepName = "profile3.Lines2d.AddBy2Points"
2334: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2335: stepName = "profile3.Lines2d.AddBy2Points"
2336: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2337: stepName = "profile3.Lines2d.AddBy2Points"
2338: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2339: stepName = "profile3.Relations2d.AddKeypoint"
2340: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2341: stepName = "profile3.Relations2d.AddKeypoint"
2342: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2343: stepName = "profile3.Relations2d.AddKeypoint"
2344: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2345: stepName = "profile3.Relations2d.AddKeypoint"
2346: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2347: stepName = "profile3.Relations2d.AddFix"
2348: profile3.Relations2d.AddFix(line4)
2349: stepName = "profile3.Relations2d.AddFix"
2350: profile3.Relations2d.AddFix(line6)
2351: stepName = "profile3.Dimensions.Constraint"
2352: profile3.Dimensions.Constraint = False
2353: stepName = "profile3.Dimensions.AddLength"
2354: dimension8 = profile3.Dimensions.AddLength(line4)
2355: stepName = "profile3.Dimensions.AddLength"
2356: dimension9 = profile3.Dimensions.AddLength(line5)
2357: stepName = "profile3.End"
2358: validation10 = profile3.[End](12)
2359: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2360: stepName = "profile3.Visible"
2361: profile3.Visible = False
2362: stepName = "helpers.BodyVolume"
2363: volume11 = BodyVolume(doc)
2364: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2365: array32 = TypedArray("Profile", New Object() {profile3})
2366: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
2367: stepName = "helpers.CheckFeature"
2368: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2369: stepName = "model.ExtrudedProtrusions.Item"
2370: feature12 = model.ExtrudedProtrusions.Item(1)
2371: stepName = "helpers.EdgeAt"
2372: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2373: stepName = "helpers.FaceAt"
2374: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2375: stepName = "helpers.BodyVolume"
2376: volume16 = BodyVolume(doc)
2377: stepName = "model.Chamfers.AddSetbackAngle"
2378: array33 = TypedArray("Edge", New Object() {edge13})
2379: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
2380: stepName = "helpers.CheckFeature"
2381: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
2383: stepName = "helpers.BasePlane"
2384: plane1 = BasePlane(doc, "XY")
2385: stepName = "doc.ProfileSets.Add"
2386: ps2 = doc.ProfileSets.Add()
2387: stepName = "ps2.Profiles.Add"
2388: profile3 = ps2.Profiles.Add(plane1)
2389: stepName = "profile3.Lines2d.AddBy2Points"
2390: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2391: stepName = "profile3.Lines2d.AddBy2Points"
2392: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2393: stepName = "profile3.Lines2d.AddBy2Points"
2394: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2395: stepName = "profile3.Lines2d.AddBy2Points"
2396: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2397: stepName = "profile3.Relations2d.AddKeypoint"
2398: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2399: stepName = "profile3.Relations2d.AddKeypoint"
2400: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2401: stepName = "profile3.Relations2d.AddKeypoint"
2402: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2403: stepName = "profile3.Relations2d.AddKeypoint"
2404: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2405: stepName = "profile3.Relations2d.AddFix"
2406: profile3.Relations2d.AddFix(line4)
2407: stepName = "profile3.Relations2d.AddFix"
2408: profile3.Relations2d.AddFix(line6)
2409: stepName = "profile3.Dimensions.Constraint"
2410: profile3.Dimensions.Constraint = False
2411: stepName = "profile3.Dimensions.AddLength"
2412: dimension8 = profile3.Dimensions.AddLength(line4)
2413: stepName = "profile3.Dimensions.AddLength"
2414: dimension9 = profile3.Dimensions.AddLength(line5)
2415: stepName = "profile3.End"
2416: validation10 = profile3.[End](12)
2417: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2418: stepName = "profile3.Visible"
2419: profile3.Visible = False
2420: stepName = "helpers.BodyVolume"
2421: volume11 = BodyVolume(doc)
2422: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2423: array34 = TypedArray("Profile", New Object() {profile3})
2424: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
2425: stepName = "helpers.CheckFeature"
2426: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2427: stepName = "model.ExtrudedProtrusions.Item"
2428: feature12 = model.ExtrudedProtrusions.Item(1)
2429: stepName = "helpers.EdgeAt"
2430: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2431: stepName = "helpers.FaceAt"
2432: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2433: stepName = "helpers.OtherFace"
2434: face15 = OtherFace(model, edge13, face14)
2435: stepName = "helpers.BodyVolume"
2436: volume17 = BodyVolume(doc)
2437: stepName = "model.Chamfers.AddSetbackAngle"
2438: array35 = TypedArray("Edge", New Object() {edge13})
2439: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
2440: stepName = "helpers.CheckFeature"
2441: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
2443: stepName = "helpers.BasePlane"
2444: plane1 = BasePlane(doc, "XY")
2445: stepName = "doc.ProfileSets.Add"
2446: ps2 = doc.ProfileSets.Add()
2447: stepName = "ps2.Profiles.Add"
2448: profile3 = ps2.Profiles.Add(plane1)
2449: stepName = "profile3.Lines2d.AddBy2Points"
2450: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2451: stepName = "profile3.Lines2d.AddBy2Points"
2452: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2453: stepName = "profile3.Lines2d.AddBy2Points"
2454: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2455: stepName = "profile3.Lines2d.AddBy2Points"
2456: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2457: stepName = "profile3.Relations2d.AddKeypoint"
2458: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2459: stepName = "profile3.Relations2d.AddKeypoint"
2460: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2461: stepName = "profile3.Relations2d.AddKeypoint"
2462: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2463: stepName = "profile3.Relations2d.AddKeypoint"
2464: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2465: stepName = "profile3.Relations2d.AddFix"
2466: profile3.Relations2d.AddFix(line4)
2467: stepName = "profile3.Relations2d.AddFix"
2468: profile3.Relations2d.AddFix(line6)
2469: stepName = "profile3.Dimensions.Constraint"
2470: profile3.Dimensions.Constraint = False
2471: stepName = "profile3.Dimensions.AddLength"
2472: dimension8 = profile3.Dimensions.AddLength(line4)
2473: stepName = "profile3.Dimensions.AddLength"
2474: dimension9 = profile3.Dimensions.AddLength(line5)
2475: stepName = "profile3.End"
2476: validation10 = profile3.[End](12)
2477: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2478: stepName = "profile3.Visible"
2479: profile3.Visible = False
2480: stepName = "helpers.BodyVolume"
2481: volume11 = BodyVolume(doc)
2482: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2483: array36 = TypedArray("Profile", New Object() {profile3})
2484: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
2485: stepName = "helpers.CheckFeature"
2486: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2487: stepName = "model.ExtrudedProtrusions.Item"
2488: feature12 = model.ExtrudedProtrusions.Item(1)
2489: stepName = "helpers.FaceAt"
2490: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2491: stepName = "helpers.BodyVolume"
2492: volume15 = BodyVolume(doc)
2493: stepName = "model.Thinwalls.Add"
2494: array37 = TypedArray("Face", New Object() {face14})
2495: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
2496: stepName = "helpers.CheckFeature"
2497: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
2499: stepName = "helpers.BasePlane"
2500: plane1 = BasePlane(doc, "XY")
2501: stepName = "doc.ProfileSets.Add"
2502: ps2 = doc.ProfileSets.Add()
2503: stepName = "ps2.Profiles.Add"
2504: profile3 = ps2.Profiles.Add(plane1)
2505: stepName = "profile3.Lines2d.AddBy2Points"
2506: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2507: stepName = "profile3.Lines2d.AddBy2Points"
2508: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2509: stepName = "profile3.Lines2d.AddBy2Points"
2510: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2511: stepName = "profile3.Lines2d.AddBy2Points"
2512: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2513: stepName = "profile3.Relations2d.AddKeypoint"
2514: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2515: stepName = "profile3.Relations2d.AddKeypoint"
2516: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2517: stepName = "profile3.Relations2d.AddKeypoint"
2518: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2519: stepName = "profile3.Relations2d.AddKeypoint"
2520: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2521: stepName = "profile3.Relations2d.AddFix"
2522: profile3.Relations2d.AddFix(line4)
2523: stepName = "profile3.Relations2d.AddFix"
2524: profile3.Relations2d.AddFix(line6)
2525: stepName = "profile3.Dimensions.Constraint"
2526: profile3.Dimensions.Constraint = False
2527: stepName = "profile3.Dimensions.AddLength"
2528: dimension8 = profile3.Dimensions.AddLength(line4)
2529: stepName = "profile3.Dimensions.AddLength"
2530: dimension9 = profile3.Dimensions.AddLength(line5)
2531: stepName = "profile3.End"
2532: validation10 = profile3.[End](12)
2533: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2534: stepName = "profile3.Visible"
2535: profile3.Visible = False
2536: stepName = "helpers.BodyVolume"
2537: volume11 = BodyVolume(doc)
2538: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2539: array38 = TypedArray("Profile", New Object() {profile3})
2540: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
2541: stepName = "helpers.CheckFeature"
2542: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2543: stepName = "model.ExtrudedProtrusions.Item"
2544: feature12 = model.ExtrudedProtrusions.Item(1)
2545: stepName = "helpers.FaceAt"
2546: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2547: stepName = "helpers.BodyVolume"
2548: volume15 = BodyVolume(doc)
2549: stepName = "model.Thinwalls.Add"
2550: array39 = TypedArray("Face", New Object() {face14})
2551: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
2552: stepName = "helpers.CheckFeature"
2553: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
2555: stepName = "helpers.BasePlane"
2556: plane1 = BasePlane(doc, "XY")
2557: stepName = "doc.ProfileSets.Add"
2558: ps2 = doc.ProfileSets.Add()
2559: stepName = "ps2.Profiles.Add"
2560: profile3 = ps2.Profiles.Add(plane1)
2561: stepName = "profile3.Lines2d.AddBy2Points"
2562: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2563: stepName = "profile3.Lines2d.AddBy2Points"
2564: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2565: stepName = "profile3.Lines2d.AddBy2Points"
2566: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2567: stepName = "profile3.Lines2d.AddBy2Points"
2568: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2569: stepName = "profile3.Relations2d.AddKeypoint"
2570: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2571: stepName = "profile3.Relations2d.AddKeypoint"
2572: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2573: stepName = "profile3.Relations2d.AddKeypoint"
2574: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2575: stepName = "profile3.Relations2d.AddKeypoint"
2576: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2577: stepName = "profile3.Relations2d.AddFix"
2578: profile3.Relations2d.AddFix(line4)
2579: stepName = "profile3.Relations2d.AddFix"
2580: profile3.Relations2d.AddFix(line6)
2581: stepName = "profile3.Dimensions.Constraint"
2582: profile3.Dimensions.Constraint = False
2583: stepName = "profile3.Dimensions.AddLength"
2584: dimension8 = profile3.Dimensions.AddLength(line4)
2585: stepName = "profile3.Dimensions.AddLength"
2586: dimension9 = profile3.Dimensions.AddLength(line5)
2587: stepName = "profile3.End"
2588: validation10 = profile3.[End](12)
2589: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2590: stepName = "profile3.Visible"
2591: profile3.Visible = False
2592: stepName = "helpers.BodyVolume"
2593: volume11 = BodyVolume(doc)
2594: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2595: array40 = TypedArray("Profile", New Object() {profile3})
2596: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
2597: stepName = "helpers.CheckFeature"
2598: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2599: stepName = "model.ExtrudedProtrusions.Item"
2600: feature12 = model.ExtrudedProtrusions.Item(1)
2601: stepName = "helpers.FaceAt"
2602: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2603: stepName = "doc.RefPlanes.AddParallelByDistance"
2604: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2605: stepName = "doc.ProfileSets.Add"
2606: ps15 = doc.ProfileSets.Add()
2607: stepName = "ps15.Profiles.Add"
2608: profile16 = ps15.Profiles.Add(plane14)
2609: stepName = "profile16.Holes2d.Add"
2610: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2611: stepName = "profile16.End"
2612: validation18 = profile16.[End](1)
2613: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2614: stepName = "profile16.Visible"
2615: profile16.Visible = False
2616: stepName = "doc.HoleDataCollection.Add"
2617: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2618: stepName = "helpers.BodyVolume"
2619: volume21 = BodyVolume(doc)
2620: stepName = "model.Holes.AddThroughAll"
2621: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2622: stepName = "helpers.CheckFeature"
2623: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2624: stepName = "helpers.BasePlane"
2625: plane22 = BasePlane(doc, "XY")
2626: stepName = "helpers.BodyVolume"
2627: volume24 = BodyVolume(doc)
2628: stepName = "model.Patterns.AddByRectangular"
2629: array41 = TypedArray("Hole", New Object() {hole20})
2630: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2631: stepName = "helpers.CheckFeature"
2632: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
2634: stepName = "helpers.BasePlane"
2635: plane1 = BasePlane(doc, "XY")
2636: stepName = "doc.ProfileSets.Add"
2637: ps2 = doc.ProfileSets.Add()
2638: stepName = "ps2.Profiles.Add"
2639: profile3 = ps2.Profiles.Add(plane1)
2640: stepName = "profile3.Lines2d.AddBy2Points"
2641: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2642: stepName = "profile3.Lines2d.AddBy2Points"
2643: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2644: stepName = "profile3.Lines2d.AddBy2Points"
2645: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2646: stepName = "profile3.Lines2d.AddBy2Points"
2647: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2648: stepName = "profile3.Relations2d.AddKeypoint"
2649: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2650: stepName = "profile3.Relations2d.AddKeypoint"
2651: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2652: stepName = "profile3.Relations2d.AddKeypoint"
2653: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2654: stepName = "profile3.Relations2d.AddKeypoint"
2655: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2656: stepName = "profile3.Relations2d.AddFix"
2657: profile3.Relations2d.AddFix(line4)
2658: stepName = "profile3.Relations2d.AddFix"
2659: profile3.Relations2d.AddFix(line6)
2660: stepName = "profile3.Dimensions.Constraint"
2661: profile3.Dimensions.Constraint = False
2662: stepName = "profile3.Dimensions.AddLength"
2663: dimension8 = profile3.Dimensions.AddLength(line4)
2664: stepName = "profile3.Dimensions.AddLength"
2665: dimension9 = profile3.Dimensions.AddLength(line5)
2666: stepName = "profile3.End"
2667: validation10 = profile3.[End](12)
2668: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2669: stepName = "profile3.Visible"
2670: profile3.Visible = False
2671: stepName = "helpers.BodyVolume"
2672: volume11 = BodyVolume(doc)
2673: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2674: array42 = TypedArray("Profile", New Object() {profile3})
2675: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
2676: stepName = "helpers.CheckFeature"
2677: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2678: stepName = "model.ExtrudedProtrusions.Item"
2679: feature12 = model.ExtrudedProtrusions.Item(1)
2680: stepName = "helpers.FaceAt"
2681: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2682: stepName = "doc.RefPlanes.AddParallelByDistance"
2683: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2684: stepName = "doc.ProfileSets.Add"
2685: ps15 = doc.ProfileSets.Add()
2686: stepName = "ps15.Profiles.Add"
2687: profile16 = ps15.Profiles.Add(plane14)
2688: stepName = "profile16.Holes2d.Add"
2689: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2690: stepName = "profile16.End"
2691: validation18 = profile16.[End](1)
2692: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2693: stepName = "profile16.Visible"
2694: profile16.Visible = False
2695: stepName = "doc.HoleDataCollection.Add"
2696: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2697: stepName = "helpers.BodyVolume"
2698: volume21 = BodyVolume(doc)
2699: stepName = "model.Holes.AddThroughAll"
2700: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2701: stepName = "helpers.CheckFeature"
2702: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2703: stepName = "helpers.BasePlane"
2704: plane22 = BasePlane(doc, "XY")
2705: stepName = "helpers.BodyVolume"
2706: volume24 = BodyVolume(doc)
2707: stepName = "model.Patterns.AddByRectangular"
2708: array43 = TypedArray("Hole", New Object() {hole20})
2709: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2710: stepName = "helpers.CheckFeature"
2711: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
2713: stepName = "helpers.BasePlane"
2714: plane1 = BasePlane(doc, "XY")
2715: stepName = "doc.ProfileSets.Add"
2716: ps2 = doc.ProfileSets.Add()
2717: stepName = "ps2.Profiles.Add"
2718: profile3 = ps2.Profiles.Add(plane1)
2719: stepName = "profile3.Circles2d.AddByCenterRadius"
2720: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2721: stepName = "profile3.Relations2d.AddFix"
2722: profile3.Relations2d.AddFix(circle4)
2723: stepName = "profile3.Dimensions.Constraint"
2724: profile3.Dimensions.Constraint = False
2725: stepName = "profile3.Dimensions.AddCircularDiameter"
2726: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2727: stepName = "profile3.End"
2728: validation6 = profile3.[End](12)
2729: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2730: stepName = "profile3.Visible"
2731: profile3.Visible = False
2732: stepName = "helpers.BodyVolume"
2733: volume7 = BodyVolume(doc)
2734: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2735: array44 = TypedArray("Profile", New Object() {profile3})
2736: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
2737: stepName = "helpers.CheckFeature"
2738: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2739: stepName = "model.ExtrudedProtrusions.Item"
2740: feature8 = model.ExtrudedProtrusions.Item(1)
2741: stepName = "helpers.FaceAt"
2742: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2743: stepName = "doc.RefPlanes.AddParallelByDistance"
2744: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2745: stepName = "doc.ProfileSets.Add"
2746: ps11 = doc.ProfileSets.Add()
2747: stepName = "ps11.Profiles.Add"
2748: profile12 = ps11.Profiles.Add(plane10)
2749: stepName = "profile12.Holes2d.Add"
2750: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2751: stepName = "profile12.End"
2752: validation14 = profile12.[End](1)
2753: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2754: stepName = "profile12.Visible"
2755: profile12.Visible = False
2756: stepName = "doc.HoleDataCollection.Add"
2757: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2758: stepName = "helpers.BodyVolume"
2759: volume17 = BodyVolume(doc)
2760: stepName = "model.Holes.AddThroughAll"
2761: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2762: stepName = "helpers.CheckFeature"
2763: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2764: stepName = "helpers.BasePlane"
2765: plane18 = BasePlane(doc, "XY")
2766: stepName = "helpers.BodyVolume"
2767: volume20 = BodyVolume(doc)
2768: stepName = "model.Patterns.AddByCircular"
2769: array45 = TypedArray("Hole", New Object() {hole16})
2770: array46 = TypedArray("Double", New Object() {0, 0, 0})
2771: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2772: stepName = "helpers.CheckFeature"
2773: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
2775: stepName = "helpers.BasePlane"
2776: plane1 = BasePlane(doc, "XY")
2777: stepName = "doc.ProfileSets.Add"
2778: ps2 = doc.ProfileSets.Add()
2779: stepName = "ps2.Profiles.Add"
2780: profile3 = ps2.Profiles.Add(plane1)
2781: stepName = "profile3.Circles2d.AddByCenterRadius"
2782: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2783: stepName = "profile3.Relations2d.AddFix"
2784: profile3.Relations2d.AddFix(circle4)
2785: stepName = "profile3.Dimensions.Constraint"
2786: profile3.Dimensions.Constraint = False
2787: stepName = "profile3.Dimensions.AddCircularDiameter"
2788: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2789: stepName = "profile3.End"
2790: validation6 = profile3.[End](12)
2791: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2792: stepName = "profile3.Visible"
2793: profile3.Visible = False
2794: stepName = "helpers.BodyVolume"
2795: volume7 = BodyVolume(doc)
2796: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2797: array47 = TypedArray("Profile", New Object() {profile3})
2798: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
2799: stepName = "helpers.CheckFeature"
2800: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2801: stepName = "model.ExtrudedProtrusions.Item"
2802: feature8 = model.ExtrudedProtrusions.Item(1)
2803: stepName = "helpers.FaceAt"
2804: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2805: stepName = "doc.RefPlanes.AddParallelByDistance"
2806: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2807: stepName = "doc.ProfileSets.Add"
2808: ps11 = doc.ProfileSets.Add()
2809: stepName = "ps11.Profiles.Add"
2810: profile12 = ps11.Profiles.Add(plane10)
2811: stepName = "profile12.Holes2d.Add"
2812: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2813: stepName = "profile12.End"
2814: validation14 = profile12.[End](1)
2815: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2816: stepName = "profile12.Visible"
2817: profile12.Visible = False
2818: stepName = "doc.HoleDataCollection.Add"
2819: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2820: stepName = "helpers.BodyVolume"
2821: volume17 = BodyVolume(doc)
2822: stepName = "model.Holes.AddThroughAll"
2823: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2824: stepName = "helpers.CheckFeature"
2825: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2826: stepName = "helpers.BasePlane"
2827: plane18 = BasePlane(doc, "XY")
2828: stepName = "helpers.BodyVolume"
2829: volume20 = BodyVolume(doc)
2830: stepName = "model.Patterns.AddByCircular"
2831: array48 = TypedArray("Hole", New Object() {hole16})
2832: array49 = TypedArray("Double", New Object() {0, 0, 0})
2833: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2834: stepName = "helpers.CheckFeature"
2835: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
2837: stepName = "helpers.BasePlane"
2838: plane1 = BasePlane(doc, "XY")
2839: stepName = "doc.ProfileSets.Add"
2840: ps2 = doc.ProfileSets.Add()
2841: stepName = "ps2.Profiles.Add"
2842: profile3 = ps2.Profiles.Add(plane1)
2843: stepName = "profile3.Lines2d.AddBy2Points"
2844: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2845: stepName = "profile3.Lines2d.AddBy2Points"
2846: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2847: stepName = "profile3.Lines2d.AddBy2Points"
2848: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2849: stepName = "profile3.Lines2d.AddBy2Points"
2850: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2851: stepName = "profile3.Relations2d.AddKeypoint"
2852: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2853: stepName = "profile3.Relations2d.AddKeypoint"
2854: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2855: stepName = "profile3.Relations2d.AddKeypoint"
2856: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2857: stepName = "profile3.Relations2d.AddKeypoint"
2858: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2859: stepName = "profile3.Relations2d.AddFix"
2860: profile3.Relations2d.AddFix(line4)
2861: stepName = "profile3.Relations2d.AddFix"
2862: profile3.Relations2d.AddFix(line6)
2863: stepName = "profile3.Dimensions.Constraint"
2864: profile3.Dimensions.Constraint = False
2865: stepName = "profile3.Dimensions.AddLength"
2866: dimension8 = profile3.Dimensions.AddLength(line4)
2867: stepName = "profile3.Dimensions.AddLength"
2868: dimension9 = profile3.Dimensions.AddLength(line5)
2869: stepName = "profile3.End"
2870: validation10 = profile3.[End](12)
2871: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2872: stepName = "profile3.Visible"
2873: profile3.Visible = False
2874: stepName = "helpers.BodyVolume"
2875: volume11 = BodyVolume(doc)
2876: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2877: array50 = TypedArray("Profile", New Object() {profile3})
2878: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
2879: stepName = "helpers.CheckFeature"
2880: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2881: stepName = "model.ExtrudedProtrusions.Item"
2882: feature12 = model.ExtrudedProtrusions.Item(1)
2883: stepName = "helpers.FaceAt"
2884: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2885: stepName = "doc.RefPlanes.AddParallelByDistance"
2886: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2887: stepName = "doc.ProfileSets.Add"
2888: ps15 = doc.ProfileSets.Add()
2889: stepName = "ps15.Profiles.Add"
2890: profile16 = ps15.Profiles.Add(plane14)
2891: stepName = "profile16.Lines2d.AddBy2Points"
2892: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
2893: stepName = "profile16.Lines2d.AddBy2Points"
2894: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
2895: stepName = "profile16.Lines2d.AddBy2Points"
2896: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
2897: stepName = "profile16.Lines2d.AddBy2Points"
2898: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
2899: stepName = "profile16.Relations2d.AddKeypoint"
2900: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2901: stepName = "profile16.Relations2d.AddKeypoint"
2902: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2903: stepName = "profile16.Relations2d.AddKeypoint"
2904: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2905: stepName = "profile16.Relations2d.AddKeypoint"
2906: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2907: stepName = "profile16.Relations2d.AddFix"
2908: profile16.Relations2d.AddFix(line17)
2909: stepName = "profile16.Relations2d.AddFix"
2910: profile16.Relations2d.AddFix(line19)
2911: stepName = "profile16.Dimensions.Constraint"
2912: profile16.Dimensions.Constraint = False
2913: stepName = "profile16.Dimensions.AddLength"
2914: dimension21 = profile16.Dimensions.AddLength(line17)
2915: stepName = "profile16.Dimensions.AddLength"
2916: dimension22 = profile16.Dimensions.AddLength(line18)
2917: stepName = "profile16.End"
2918: validation23 = profile16.[End](1)
2919: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2920: stepName = "profile16.Visible"
2921: profile16.Visible = False
2922: stepName = "helpers.BodyVolume"
2923: volume25 = BodyVolume(doc)
2924: stepName = "model.ExtrudedProtrusions.AddFinite"
2925: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2926: stepName = "helpers.CheckFeature"
2927: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2928: stepName = "helpers.BasePlane"
2929: plane26 = BasePlane(doc, "XZ")
2930: stepName = "helpers.BodyVolume"
2931: volume28 = BodyVolume(doc)
2932: stepName = "model.MirrorCopies.Add"
2933: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2934: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
2935: stepName = "helpers.CheckFeature"
2936: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
2938: stepName = "helpers.BasePlane"
2939: plane1 = BasePlane(doc, "XY")
2940: stepName = "doc.ProfileSets.Add"
2941: ps2 = doc.ProfileSets.Add()
2942: stepName = "ps2.Profiles.Add"
2943: profile3 = ps2.Profiles.Add(plane1)
2944: stepName = "profile3.Lines2d.AddBy2Points"
2945: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2946: stepName = "profile3.Lines2d.AddBy2Points"
2947: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2948: stepName = "profile3.Lines2d.AddBy2Points"
2949: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2950: stepName = "profile3.Lines2d.AddBy2Points"
2951: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2952: stepName = "profile3.Relations2d.AddKeypoint"
2953: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2954: stepName = "profile3.Relations2d.AddKeypoint"
2955: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2956: stepName = "profile3.Relations2d.AddKeypoint"
2957: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2958: stepName = "profile3.Relations2d.AddKeypoint"
2959: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2960: stepName = "profile3.Relations2d.AddFix"
2961: profile3.Relations2d.AddFix(line4)
2962: stepName = "profile3.Relations2d.AddFix"
2963: profile3.Relations2d.AddFix(line6)
2964: stepName = "profile3.Dimensions.Constraint"
2965: profile3.Dimensions.Constraint = False
2966: stepName = "profile3.Dimensions.AddLength"
2967: dimension8 = profile3.Dimensions.AddLength(line4)
2968: stepName = "profile3.Dimensions.AddLength"
2969: dimension9 = profile3.Dimensions.AddLength(line5)
2970: stepName = "profile3.End"
2971: validation10 = profile3.[End](12)
2972: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2973: stepName = "profile3.Visible"
2974: profile3.Visible = False
2975: stepName = "helpers.BodyVolume"
2976: volume11 = BodyVolume(doc)
2977: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2978: array52 = TypedArray("Profile", New Object() {profile3})
2979: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
2980: stepName = "helpers.CheckFeature"
2981: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2982: stepName = "model.ExtrudedProtrusions.Item"
2983: feature12 = model.ExtrudedProtrusions.Item(1)
2984: stepName = "helpers.FaceAt"
2985: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2986: stepName = "doc.RefPlanes.AddParallelByDistance"
2987: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2988: stepName = "doc.ProfileSets.Add"
2989: ps15 = doc.ProfileSets.Add()
2990: stepName = "ps15.Profiles.Add"
2991: profile16 = ps15.Profiles.Add(plane14)
2992: stepName = "profile16.Lines2d.AddBy2Points"
2993: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
2994: stepName = "profile16.Lines2d.AddBy2Points"
2995: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
2996: stepName = "profile16.Lines2d.AddBy2Points"
2997: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
2998: stepName = "profile16.Lines2d.AddBy2Points"
2999: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
3000: stepName = "profile16.Relations2d.AddKeypoint"
3001: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3002: stepName = "profile16.Relations2d.AddKeypoint"
3003: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3004: stepName = "profile16.Relations2d.AddKeypoint"
3005: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3006: stepName = "profile16.Relations2d.AddKeypoint"
3007: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3008: stepName = "profile16.Relations2d.AddFix"
3009: profile16.Relations2d.AddFix(line17)
3010: stepName = "profile16.Relations2d.AddFix"
3011: profile16.Relations2d.AddFix(line19)
3012: stepName = "profile16.Dimensions.Constraint"
3013: profile16.Dimensions.Constraint = False
3014: stepName = "profile16.Dimensions.AddLength"
3015: dimension21 = profile16.Dimensions.AddLength(line17)
3016: stepName = "profile16.Dimensions.AddLength"
3017: dimension22 = profile16.Dimensions.AddLength(line18)
3018: stepName = "profile16.End"
3019: validation23 = profile16.[End](1)
3020: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3021: stepName = "profile16.Visible"
3022: profile16.Visible = False
3023: stepName = "helpers.BodyVolume"
3024: volume25 = BodyVolume(doc)
3025: stepName = "model.ExtrudedProtrusions.AddFinite"
3026: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3027: stepName = "helpers.CheckFeature"
3028: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3029: stepName = "helpers.BasePlane"
3030: plane26 = BasePlane(doc, "XZ")
3031: stepName = "helpers.BodyVolume"
3032: volume28 = BodyVolume(doc)
3033: stepName = "model.MirrorCopies.Add"
3034: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
3035: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
3036: stepName = "helpers.CheckFeature"
3037: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
3039: stepName = "helpers.BasePlane"
3040: plane1 = BasePlane(doc, "XY")
3041: stepName = "doc.ProfileSets.Add"
3042: ps2 = doc.ProfileSets.Add()
3043: stepName = "ps2.Profiles.Add"
3044: profile3 = ps2.Profiles.Add(plane1)
3045: stepName = "profile3.Lines2d.AddBy2Points"
3046: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3047: stepName = "profile3.Dimensions.Constraint"
3048: profile3.Dimensions.Constraint = False
3049: stepName = "profile3.Dimensions.AddLength"
3050: dimension5 = profile3.Dimensions.AddLength(line4)
3051: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3052: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3053: stepName = "profile3.Dimensions.Constraint"
3054: profile3.Dimensions.Constraint = False
3055: stepName = "profile3.Dimensions.AddCircularDiameter"
3056: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3057: stepName = "profile3.Lines2d.AddBy2Points"
3058: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3059: stepName = "profile3.Dimensions.Constraint"
3060: profile3.Dimensions.Constraint = False
3061: stepName = "profile3.Dimensions.AddLength"
3062: dimension9 = profile3.Dimensions.AddLength(line8)
3063: stepName = "profile3.Relations2d.AddKeypoint"
3064: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3065: stepName = "profile3.Relations2d.AddKeypoint"
3066: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3067: stepName = "profile3.Relations2d.AddFix"
3068: profile3.Relations2d.AddFix(line4)
3069: stepName = "profile3.End"
3070: validation10 = profile3.[End](12)
3071: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3072: stepName = "profile3.Visible"
3073: profile3.Visible = False
3074: stepName = "helpers.BasePlane"
3075: plane11 = BasePlane(doc, "YZ")
3076: stepName = "doc.ProfileSets.Add"
3077: ps12 = doc.ProfileSets.Add()
3078: stepName = "ps12.Profiles.Add"
3079: profile13 = ps12.Profiles.Add(plane11)
3080: stepName = "profile13.Circles2d.AddByCenterRadius"
3081: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
3082: stepName = "profile13.Relations2d.AddFix"
3083: profile13.Relations2d.AddFix(circle14)
3084: stepName = "profile13.Dimensions.Constraint"
3085: profile13.Dimensions.Constraint = False
3086: stepName = "profile13.Dimensions.AddCircularDiameter"
3087: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3088: stepName = "profile13.End"
3089: validation16 = profile13.[End](1)
3090: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3091: stepName = "profile13.Visible"
3092: profile13.Visible = False
3093: stepName = "helpers.BodyVolume"
3094: volume17 = BodyVolume(doc)
3095: stepName = "doc.Models.AddSweptProtrusion"
3096: array54 = TypedArray("Profile", New Object() {profile3})
3097: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3098: array56 = TypedArray("Profile", New Object() {profile13})
3099: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3100: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3101: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3102: stepName = "helpers.CheckFeature"
3103: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3104: stepName = "model.SweptProtrusions.Item"
3105: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
3107: stepName = "helpers.BasePlane"
3108: plane1 = BasePlane(doc, "XY")
3109: stepName = "doc.ProfileSets.Add"
3110: ps2 = doc.ProfileSets.Add()
3111: stepName = "ps2.Profiles.Add"
3112: profile3 = ps2.Profiles.Add(plane1)
3113: stepName = "profile3.Lines2d.AddBy2Points"
3114: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3115: stepName = "profile3.Dimensions.Constraint"
3116: profile3.Dimensions.Constraint = False
3117: stepName = "profile3.Dimensions.AddLength"
3118: dimension5 = profile3.Dimensions.AddLength(line4)
3119: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3120: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3121: stepName = "profile3.Dimensions.Constraint"
3122: profile3.Dimensions.Constraint = False
3123: stepName = "profile3.Dimensions.AddCircularDiameter"
3124: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3125: stepName = "profile3.Lines2d.AddBy2Points"
3126: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3127: stepName = "profile3.Dimensions.Constraint"
3128: profile3.Dimensions.Constraint = False
3129: stepName = "profile3.Dimensions.AddLength"
3130: dimension9 = profile3.Dimensions.AddLength(line8)
3131: stepName = "profile3.Relations2d.AddKeypoint"
3132: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3133: stepName = "profile3.Relations2d.AddKeypoint"
3134: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3135: stepName = "profile3.Relations2d.AddFix"
3136: profile3.Relations2d.AddFix(line4)
3137: stepName = "profile3.End"
3138: validation10 = profile3.[End](12)
3139: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3140: stepName = "profile3.Visible"
3141: profile3.Visible = False
3142: stepName = "helpers.BasePlane"
3143: plane11 = BasePlane(doc, "YZ")
3144: stepName = "doc.ProfileSets.Add"
3145: ps12 = doc.ProfileSets.Add()
3146: stepName = "ps12.Profiles.Add"
3147: profile13 = ps12.Profiles.Add(plane11)
3148: stepName = "profile13.Circles2d.AddByCenterRadius"
3149: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
3150: stepName = "profile13.Relations2d.AddFix"
3151: profile13.Relations2d.AddFix(circle14)
3152: stepName = "profile13.Dimensions.Constraint"
3153: profile13.Dimensions.Constraint = False
3154: stepName = "profile13.Dimensions.AddCircularDiameter"
3155: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3156: stepName = "profile13.End"
3157: validation16 = profile13.[End](1)
3158: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3159: stepName = "profile13.Visible"
3160: profile13.Visible = False
3161: stepName = "helpers.BodyVolume"
3162: volume17 = BodyVolume(doc)
3163: stepName = "doc.Models.AddSweptProtrusion"
3164: array59 = TypedArray("Profile", New Object() {profile3})
3165: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3166: array61 = TypedArray("Profile", New Object() {profile13})
3167: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3168: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3169: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3170: stepName = "helpers.CheckFeature"
3171: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3172: stepName = "model.SweptProtrusions.Item"
3173: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
3175: stepName = "helpers.BasePlane"
3176: plane1 = BasePlane(doc, "XY")
3177: stepName = "doc.ProfileSets.Add"
3178: ps2 = doc.ProfileSets.Add()
3179: stepName = "ps2.Profiles.Add"
3180: profile3 = ps2.Profiles.Add(plane1)
3181: stepName = "profile3.Lines2d.AddBy2Points"
3182: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3183: stepName = "profile3.Lines2d.AddBy2Points"
3184: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3185: stepName = "profile3.Lines2d.AddBy2Points"
3186: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3187: stepName = "profile3.Lines2d.AddBy2Points"
3188: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3189: stepName = "profile3.Relations2d.AddKeypoint"
3190: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3191: stepName = "profile3.Relations2d.AddKeypoint"
3192: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3193: stepName = "profile3.Relations2d.AddKeypoint"
3194: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3195: stepName = "profile3.Relations2d.AddKeypoint"
3196: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3197: stepName = "profile3.Relations2d.AddFix"
3198: profile3.Relations2d.AddFix(line4)
3199: stepName = "profile3.Relations2d.AddFix"
3200: profile3.Relations2d.AddFix(line6)
3201: stepName = "profile3.Dimensions.Constraint"
3202: profile3.Dimensions.Constraint = False
3203: stepName = "profile3.Dimensions.AddLength"
3204: dimension8 = profile3.Dimensions.AddLength(line4)
3205: stepName = "profile3.Dimensions.AddLength"
3206: dimension9 = profile3.Dimensions.AddLength(line5)
3207: stepName = "profile3.End"
3208: validation10 = profile3.[End](1)
3209: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3210: stepName = "profile3.Visible"
3211: profile3.Visible = False
3212: stepName = "helpers.BasePlane"
3213: plane11 = BasePlane(doc, "XY")
3214: stepName = "doc.RefPlanes.AddParallelByDistance"
3215: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
3216: stepName = "doc.ProfileSets.Add"
3217: ps13 = doc.ProfileSets.Add()
3218: stepName = "ps13.Profiles.Add"
3219: profile14 = ps13.Profiles.Add(plane12)
3220: stepName = "profile14.Circles2d.AddByCenterRadius"
3221: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
3222: stepName = "profile14.Relations2d.AddFix"
3223: profile14.Relations2d.AddFix(circle15)
3224: stepName = "profile14.Dimensions.Constraint"
3225: profile14.Dimensions.Constraint = False
3226: stepName = "profile14.Dimensions.AddCircularDiameter"
3227: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3228: stepName = "profile14.End"
3229: validation17 = profile14.[End](1)
3230: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3231: stepName = "profile14.Visible"
3232: profile14.Visible = False
3233: stepName = "helpers.ValidateLoftSections"
3234: array64 = TypedArray("Profile", New Object() {profile3, profile14})
3235: array65 = TypedArray("Object", New Object() {plane1, plane12})
3236: ValidateLoftSections(array64, array65)
3237: stepName = "helpers.BodyVolume"
3238: volume18 = BodyVolume(doc)
3239: stepName = "doc.Models.AddLoftedProtrusion"
3240: array66 = TypedArray("Profile", New Object() {profile3, profile14})
3241: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3242: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3243: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3244: stepName = "helpers.CheckFeature"
3245: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3246: stepName = "model.LoftedProtrusions.Item"
3247: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
3249: stepName = "helpers.BasePlane"
3250: plane1 = BasePlane(doc, "XY")
3251: stepName = "doc.ProfileSets.Add"
3252: ps2 = doc.ProfileSets.Add()
3253: stepName = "ps2.Profiles.Add"
3254: profile3 = ps2.Profiles.Add(plane1)
3255: stepName = "profile3.Lines2d.AddBy2Points"
3256: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3257: stepName = "profile3.Lines2d.AddBy2Points"
3258: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3259: stepName = "profile3.Lines2d.AddBy2Points"
3260: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3261: stepName = "profile3.Lines2d.AddBy2Points"
3262: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3263: stepName = "profile3.Relations2d.AddKeypoint"
3264: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3265: stepName = "profile3.Relations2d.AddKeypoint"
3266: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3267: stepName = "profile3.Relations2d.AddKeypoint"
3268: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3269: stepName = "profile3.Relations2d.AddKeypoint"
3270: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3271: stepName = "profile3.Relations2d.AddFix"
3272: profile3.Relations2d.AddFix(line4)
3273: stepName = "profile3.Relations2d.AddFix"
3274: profile3.Relations2d.AddFix(line6)
3275: stepName = "profile3.Dimensions.Constraint"
3276: profile3.Dimensions.Constraint = False
3277: stepName = "profile3.Dimensions.AddLength"
3278: dimension8 = profile3.Dimensions.AddLength(line4)
3279: stepName = "profile3.Dimensions.AddLength"
3280: dimension9 = profile3.Dimensions.AddLength(line5)
3281: stepName = "profile3.End"
3282: validation10 = profile3.[End](1)
3283: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3284: stepName = "profile3.Visible"
3285: profile3.Visible = False
3286: stepName = "helpers.BasePlane"
3287: plane11 = BasePlane(doc, "XY")
3288: stepName = "doc.RefPlanes.AddParallelByDistance"
3289: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
3290: stepName = "doc.ProfileSets.Add"
3291: ps13 = doc.ProfileSets.Add()
3292: stepName = "ps13.Profiles.Add"
3293: profile14 = ps13.Profiles.Add(plane12)
3294: stepName = "profile14.Circles2d.AddByCenterRadius"
3295: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
3296: stepName = "profile14.Relations2d.AddFix"
3297: profile14.Relations2d.AddFix(circle15)
3298: stepName = "profile14.Dimensions.Constraint"
3299: profile14.Dimensions.Constraint = False
3300: stepName = "profile14.Dimensions.AddCircularDiameter"
3301: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3302: stepName = "profile14.End"
3303: validation17 = profile14.[End](1)
3304: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3305: stepName = "profile14.Visible"
3306: profile14.Visible = False
3307: stepName = "helpers.ValidateLoftSections"
3308: array69 = TypedArray("Profile", New Object() {profile3, profile14})
3309: array70 = TypedArray("Object", New Object() {plane1, plane12})
3310: ValidateLoftSections(array69, array70)
3311: stepName = "helpers.BodyVolume"
3312: volume18 = BodyVolume(doc)
3313: stepName = "doc.Models.AddLoftedProtrusion"
3314: array71 = TypedArray("Profile", New Object() {profile3, profile14})
3315: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3316: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3317: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3318: stepName = "helpers.CheckFeature"
3319: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3320: stepName = "model.LoftedProtrusions.Item"
3321: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
3323: stepName = "helpers.ParametricPlate"
3324: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
3325: stepName = "helpers.CheckFeature"
3326: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
3328: stepName = "helpers.ParametricPlate"
3329: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
3330: stepName = "helpers.CheckFeature"
3331: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
3333: stepName = "helpers.BasePlane"
3334: plane1 = BasePlane(doc, "XY")
3335: stepName = "doc.RefPlanes.AddParallelByDistance"
3336: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
3337: stepName = "doc.ProfileSets.Add"
3338: ps3 = doc.ProfileSets.Add()
3339: stepName = "ps3.Profiles.Add"
3340: profile4 = ps3.Profiles.Add(plane2)
3341: stepName = "profile4.Circles2d.AddByCenterRadius"
3342: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
3343: stepName = "profile4.Relations2d.AddFix"
3344: profile4.Relations2d.AddFix(circle5)
3345: stepName = "profile4.Dimensions.Constraint"
3346: profile4.Dimensions.Constraint = False
3347: stepName = "profile4.Dimensions.AddCircularDiameter"
3348: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3349: stepName = "profile4.End"
3350: validation7 = profile4.[End](12)
3351: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3352: stepName = "profile4.Visible"
3353: profile4.Visible = False
3354: stepName = "helpers.BodyVolume"
3355: volume8 = BodyVolume(doc)
3356: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3357: array74 = TypedArray("Profile", New Object() {profile4})
3358: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
3359: stepName = "helpers.CheckFeature"
3360: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3361: stepName = "model.ExtrudedProtrusions.Item"
3362: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
3364: stepName = "helpers.BasePlane"
3365: plane1 = BasePlane(doc, "XY")
3366: stepName = "doc.RefPlanes.AddParallelByDistance"
3367: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
3368: stepName = "doc.ProfileSets.Add"
3369: ps3 = doc.ProfileSets.Add()
3370: stepName = "ps3.Profiles.Add"
3371: profile4 = ps3.Profiles.Add(plane2)
3372: stepName = "profile4.Circles2d.AddByCenterRadius"
3373: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
3374: stepName = "profile4.Relations2d.AddFix"
3375: profile4.Relations2d.AddFix(circle5)
3376: stepName = "profile4.Dimensions.Constraint"
3377: profile4.Dimensions.Constraint = False
3378: stepName = "profile4.Dimensions.AddCircularDiameter"
3379: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3380: stepName = "profile4.End"
3381: validation7 = profile4.[End](12)
3382: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3383: stepName = "profile4.Visible"
3384: profile4.Visible = False
3385: stepName = "helpers.BodyVolume"
3386: volume8 = BodyVolume(doc)
3387: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3388: array75 = TypedArray("Profile", New Object() {profile4})
3389: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
3390: stepName = "helpers.CheckFeature"
3391: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3392: stepName = "model.ExtrudedProtrusions.Item"
3393: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
3395: stepName = "helpers.Path3D"
3396: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
3397: path1 = Path3D(doc, array76)
3398: stepName = "helpers.BasePlane"
3399: plane2 = BasePlane(doc, "YZ")
3400: stepName = "doc.ProfileSets.Add"
3401: ps3 = doc.ProfileSets.Add()
3402: stepName = "ps3.Profiles.Add"
3403: profile4 = ps3.Profiles.Add(plane2)
3404: stepName = "profile4.Circles2d.AddByCenterRadius"
3405: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3406: stepName = "profile4.Relations2d.AddFix"
3407: profile4.Relations2d.AddFix(circle5)
3408: stepName = "profile4.Dimensions.Constraint"
3409: profile4.Dimensions.Constraint = False
3410: stepName = "profile4.Dimensions.AddCircularDiameter"
3411: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3412: stepName = "profile4.End"
3413: validation7 = profile4.[End](1)
3414: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3415: stepName = "profile4.Visible"
3416: profile4.Visible = False
3417: stepName = "helpers.BodyVolume"
3418: volume8 = BodyVolume(doc)
3419: stepName = "helpers.Sweep3D"
3420: model = Sweep3D(doc, path1, profile4)
3421: stepName = "helpers.CheckFeature"
3422: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3423: stepName = "model.SweptProtrusions.Item"
3424: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
3426: stepName = "helpers.Path3D"
3427: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
3428: path1 = Path3D(doc, array77)
3429: stepName = "helpers.BasePlane"
3430: plane2 = BasePlane(doc, "YZ")
3431: stepName = "doc.ProfileSets.Add"
3432: ps3 = doc.ProfileSets.Add()
3433: stepName = "ps3.Profiles.Add"
3434: profile4 = ps3.Profiles.Add(plane2)
3435: stepName = "profile4.Circles2d.AddByCenterRadius"
3436: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3437: stepName = "profile4.Relations2d.AddFix"
3438: profile4.Relations2d.AddFix(circle5)
3439: stepName = "profile4.Dimensions.Constraint"
3440: profile4.Dimensions.Constraint = False
3441: stepName = "profile4.Dimensions.AddCircularDiameter"
3442: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3443: stepName = "profile4.End"
3444: validation7 = profile4.[End](1)
3445: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3446: stepName = "profile4.Visible"
3447: profile4.Visible = False
3448: stepName = "helpers.BodyVolume"
3449: volume8 = BodyVolume(doc)
3450: stepName = "helpers.Sweep3D"
3451: model = Sweep3D(doc, path1, profile4)
3452: stepName = "helpers.CheckFeature"
3453: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3454: stepName = "model.SweptProtrusions.Item"
3455: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
3457: stepName = "helpers.BasePlane"
3458: plane1 = BasePlane(doc, "XY")
3459: stepName = "doc.ProfileSets.Add"
3460: ps2 = doc.ProfileSets.Add()
3461: stepName = "ps2.Profiles.Add"
3462: profile3 = ps2.Profiles.Add(plane1)
3463: stepName = "profile3.Lines2d.AddBy2Points"
3464: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3465: stepName = "profile3.Lines2d.AddBy2Points"
3466: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3467: stepName = "profile3.Lines2d.AddBy2Points"
3468: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3469: stepName = "profile3.Lines2d.AddBy2Points"
3470: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3471: stepName = "profile3.Relations2d.AddKeypoint"
3472: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3473: stepName = "profile3.Relations2d.AddKeypoint"
3474: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3475: stepName = "profile3.Relations2d.AddKeypoint"
3476: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3477: stepName = "profile3.Relations2d.AddKeypoint"
3478: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3479: stepName = "profile3.Relations2d.AddFix"
3480: profile3.Relations2d.AddFix(line4)
3481: stepName = "profile3.Relations2d.AddFix"
3482: profile3.Relations2d.AddFix(line6)
3483: stepName = "profile3.Dimensions.Constraint"
3484: profile3.Dimensions.Constraint = False
3485: stepName = "profile3.Dimensions.AddLength"
3486: dimension8 = profile3.Dimensions.AddLength(line4)
3487: stepName = "profile3.Dimensions.AddLength"
3488: dimension9 = profile3.Dimensions.AddLength(line5)
3489: stepName = "profile3.End"
3490: validation10 = profile3.[End](12)
3491: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3492: stepName = "profile3.Visible"
3493: profile3.Visible = False
3494: stepName = "helpers.BodyVolume"
3495: volume11 = BodyVolume(doc)
3496: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3497: array78 = TypedArray("Profile", New Object() {profile3})
3498: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
3499: stepName = "helpers.CheckFeature"
3500: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3501: stepName = "model.ExtrudedProtrusions.Item"
3502: feature12 = model.ExtrudedProtrusions.Item(1)
3503: stepName = "helpers.ApplyAppearance"
3504: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
3506: stepName = "helpers.BasePlane"
3507: plane1 = BasePlane(doc, "XY")
3508: stepName = "doc.ProfileSets.Add"
3509: ps2 = doc.ProfileSets.Add()
3510: stepName = "ps2.Profiles.Add"
3511: profile3 = ps2.Profiles.Add(plane1)
3512: stepName = "profile3.Lines2d.AddBy2Points"
3513: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3514: stepName = "profile3.Lines2d.AddBy2Points"
3515: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3516: stepName = "profile3.Lines2d.AddBy2Points"
3517: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3518: stepName = "profile3.Lines2d.AddBy2Points"
3519: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3520: stepName = "profile3.Relations2d.AddKeypoint"
3521: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3522: stepName = "profile3.Relations2d.AddKeypoint"
3523: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3524: stepName = "profile3.Relations2d.AddKeypoint"
3525: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3526: stepName = "profile3.Relations2d.AddKeypoint"
3527: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3528: stepName = "profile3.Relations2d.AddFix"
3529: profile3.Relations2d.AddFix(line4)
3530: stepName = "profile3.Relations2d.AddFix"
3531: profile3.Relations2d.AddFix(line6)
3532: stepName = "profile3.Dimensions.Constraint"
3533: profile3.Dimensions.Constraint = False
3534: stepName = "profile3.Dimensions.AddLength"
3535: dimension8 = profile3.Dimensions.AddLength(line4)
3536: stepName = "profile3.Dimensions.AddLength"
3537: dimension9 = profile3.Dimensions.AddLength(line5)
3538: stepName = "profile3.End"
3539: validation10 = profile3.[End](12)
3540: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3541: stepName = "profile3.Visible"
3542: profile3.Visible = False
3543: stepName = "helpers.BodyVolume"
3544: volume11 = BodyVolume(doc)
3545: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3546: array79 = TypedArray("Profile", New Object() {profile3})
3547: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
3548: stepName = "helpers.CheckFeature"
3549: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3550: stepName = "model.ExtrudedProtrusions.Item"
3551: feature12 = model.ExtrudedProtrusions.Item(1)
3552: stepName = "helpers.ApplyAppearance"
3553: ApplyAppearance(doc, model, "red", "model")
3554: stepName = "helpers.ApplyAppearance"
3555: ApplyAppearance(doc, model, "red", "model")
3556: stepName = "helpers.FaceAt"
3557: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3558: stepName = "helpers.ApplyAppearance"
3559: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
3561: stepName = "helpers.BasePlane"
3562: plane1 = BasePlane(doc, "XY")
3563: stepName = "doc.ProfileSets.Add"
3564: ps2 = doc.ProfileSets.Add()
3565: stepName = "ps2.Profiles.Add"
3566: profile3 = ps2.Profiles.Add(plane1)
3567: stepName = "profile3.Circles2d.AddByCenterRadius"
3568: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
3569: stepName = "profile3.Relations2d.AddFix"
3570: profile3.Relations2d.AddFix(circle4)
3571: stepName = "profile3.Dimensions.Constraint"
3572: profile3.Dimensions.Constraint = False
3573: stepName = "profile3.Dimensions.AddCircularDiameter"
3574: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3575: stepName = "profile3.End"
3576: validation6 = profile3.[End](12)
3577: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3578: stepName = "profile3.Visible"
3579: profile3.Visible = False
3580: stepName = "helpers.BodyVolume"
3581: volume7 = BodyVolume(doc)
3582: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3583: array80 = TypedArray("Profile", New Object() {profile3})
3584: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
3585: stepName = "helpers.CheckFeature"
3586: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3587: stepName = "model.ExtrudedProtrusions.Item"
3588: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
3590: stepName = "helpers.BasePlane"
3591: plane1 = BasePlane(doc, "XY")
3592: stepName = "doc.ProfileSets.Add"
3593: ps2 = doc.ProfileSets.Add()
3594: stepName = "ps2.Profiles.Add"
3595: profile3 = ps2.Profiles.Add(plane1)
3596: stepName = "profile3.Lines2d.AddBy2Points"
3597: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3598: stepName = "profile3.Lines2d.AddBy2Points"
3599: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3600: stepName = "profile3.Lines2d.AddBy2Points"
3601: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3602: stepName = "profile3.Lines2d.AddBy2Points"
3603: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3604: stepName = "profile3.Relations2d.AddKeypoint"
3605: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3606: stepName = "profile3.Relations2d.AddKeypoint"
3607: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3608: stepName = "profile3.Relations2d.AddKeypoint"
3609: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3610: stepName = "profile3.Relations2d.AddKeypoint"
3611: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3612: stepName = "profile3.Relations2d.AddFix"
3613: profile3.Relations2d.AddFix(line4)
3614: stepName = "profile3.Relations2d.AddFix"
3615: profile3.Relations2d.AddFix(line6)
3616: stepName = "profile3.Dimensions.Constraint"
3617: profile3.Dimensions.Constraint = False
3618: stepName = "profile3.Dimensions.AddLength"
3619: dimension8 = profile3.Dimensions.AddLength(line4)
3620: stepName = "profile3.Dimensions.AddLength"
3621: dimension9 = profile3.Dimensions.AddLength(line5)
3622: stepName = "profile3.End"
3623: validation10 = profile3.[End](12)
3624: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3625: stepName = "profile3.Visible"
3626: profile3.Visible = False
3627: stepName = "doc.SetGlobalParameter"
3628: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3629: stepName = "doc.SetGlobalParameter"
3630: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3631: stepName = "doc.SetGlobalParameter"
3632: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3633: stepName = "helpers.BodyVolume"
3634: volume11 = BodyVolume(doc)
3635: stepName = "doc.Models.AddBaseTab"
3636: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3637: stepName = "helpers.CheckFeature"
3638: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
3640: stepName = "helpers.BasePlane"
3641: plane1 = BasePlane(doc, "XY")
3642: stepName = "doc.ProfileSets.Add"
3643: ps2 = doc.ProfileSets.Add()
3644: stepName = "ps2.Profiles.Add"
3645: profile3 = ps2.Profiles.Add(plane1)
3646: stepName = "profile3.Lines2d.AddBy2Points"
3647: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3648: stepName = "profile3.Lines2d.AddBy2Points"
3649: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3650: stepName = "profile3.Lines2d.AddBy2Points"
3651: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3652: stepName = "profile3.Lines2d.AddBy2Points"
3653: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3654: stepName = "profile3.Relations2d.AddKeypoint"
3655: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3656: stepName = "profile3.Relations2d.AddKeypoint"
3657: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3658: stepName = "profile3.Relations2d.AddKeypoint"
3659: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3660: stepName = "profile3.Relations2d.AddKeypoint"
3661: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3662: stepName = "profile3.Relations2d.AddFix"
3663: profile3.Relations2d.AddFix(line4)
3664: stepName = "profile3.Relations2d.AddFix"
3665: profile3.Relations2d.AddFix(line6)
3666: stepName = "profile3.Dimensions.Constraint"
3667: profile3.Dimensions.Constraint = False
3668: stepName = "profile3.Dimensions.AddLength"
3669: dimension8 = profile3.Dimensions.AddLength(line4)
3670: stepName = "profile3.Dimensions.AddLength"
3671: dimension9 = profile3.Dimensions.AddLength(line5)
3672: stepName = "profile3.End"
3673: validation10 = profile3.[End](12)
3674: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3675: stepName = "profile3.Visible"
3676: profile3.Visible = False
3677: stepName = "doc.SetGlobalParameter"
3678: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
3679: stepName = "doc.SetGlobalParameter"
3680: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3681: stepName = "doc.SetGlobalParameter"
3682: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3683: stepName = "helpers.BodyVolume"
3684: volume11 = BodyVolume(doc)
3685: stepName = "doc.Models.AddBaseTab"
3686: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3687: stepName = "helpers.CheckFeature"
3688: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
3690: stepName = "helpers.BasePlane"
3691: plane1 = BasePlane(doc, "XY")
3692: stepName = "doc.ProfileSets.Add"
3693: ps2 = doc.ProfileSets.Add()
3694: stepName = "ps2.Profiles.Add"
3695: profile3 = ps2.Profiles.Add(plane1)
3696: stepName = "profile3.Lines2d.AddBy2Points"
3697: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3698: stepName = "profile3.Lines2d.AddBy2Points"
3699: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3700: stepName = "profile3.Lines2d.AddBy2Points"
3701: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3702: stepName = "profile3.Lines2d.AddBy2Points"
3703: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3704: stepName = "profile3.Relations2d.AddKeypoint"
3705: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3706: stepName = "profile3.Relations2d.AddKeypoint"
3707: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3708: stepName = "profile3.Relations2d.AddKeypoint"
3709: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3710: stepName = "profile3.Relations2d.AddKeypoint"
3711: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3712: stepName = "profile3.Relations2d.AddFix"
3713: profile3.Relations2d.AddFix(line4)
3714: stepName = "profile3.Relations2d.AddFix"
3715: profile3.Relations2d.AddFix(line6)
3716: stepName = "profile3.Dimensions.Constraint"
3717: profile3.Dimensions.Constraint = False
3718: stepName = "profile3.Dimensions.AddLength"
3719: dimension8 = profile3.Dimensions.AddLength(line4)
3720: stepName = "profile3.Dimensions.AddLength"
3721: dimension9 = profile3.Dimensions.AddLength(line5)
3722: stepName = "profile3.End"
3723: validation10 = profile3.[End](12)
3724: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3725: stepName = "profile3.Visible"
3726: profile3.Visible = False
3727: stepName = "doc.SetGlobalParameter"
3728: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3729: stepName = "doc.SetGlobalParameter"
3730: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3731: stepName = "doc.SetGlobalParameter"
3732: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3733: stepName = "helpers.BodyVolume"
3734: volume11 = BodyVolume(doc)
3735: stepName = "doc.Models.AddBaseTab"
3736: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3737: stepName = "helpers.CheckFeature"
3738: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3739: stepName = "helpers.EdgeAt"
3740: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3741: stepName = "helpers.FlangeDiagnostic"
3742: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
3743: stepName = "helpers.BodyVolume"
3744: volume15 = BodyVolume(doc)
3745: stepName = "model.Flanges.Add"
3746: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3747: stepName = "helpers.CheckFeature"
3748: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02b"
3750: stepName = "helpers.BasePlane"
3751: plane1 = BasePlane(doc, "XY")
3752: stepName = "doc.ProfileSets.Add"
3753: ps2 = doc.ProfileSets.Add()
3754: stepName = "ps2.Profiles.Add"
3755: profile3 = ps2.Profiles.Add(plane1)
3756: stepName = "profile3.Lines2d.AddBy2Points"
3757: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3758: stepName = "profile3.Lines2d.AddBy2Points"
3759: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3760: stepName = "profile3.Lines2d.AddBy2Points"
3761: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3762: stepName = "profile3.Lines2d.AddBy2Points"
3763: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3764: stepName = "profile3.Relations2d.AddKeypoint"
3765: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3766: stepName = "profile3.Relations2d.AddKeypoint"
3767: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3768: stepName = "profile3.Relations2d.AddKeypoint"
3769: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3770: stepName = "profile3.Relations2d.AddKeypoint"
3771: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3772: stepName = "profile3.Relations2d.AddFix"
3773: profile3.Relations2d.AddFix(line4)
3774: stepName = "profile3.Relations2d.AddFix"
3775: profile3.Relations2d.AddFix(line6)
3776: stepName = "profile3.Dimensions.Constraint"
3777: profile3.Dimensions.Constraint = False
3778: stepName = "profile3.Dimensions.AddLength"
3779: dimension8 = profile3.Dimensions.AddLength(line4)
3780: stepName = "profile3.Dimensions.AddLength"
3781: dimension9 = profile3.Dimensions.AddLength(line5)
3782: stepName = "profile3.End"
3783: validation10 = profile3.[End](12)
3784: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3785: stepName = "profile3.Visible"
3786: profile3.Visible = False
3787: stepName = "doc.SetGlobalParameter"
3788: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3789: stepName = "doc.SetGlobalParameter"
3790: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3791: stepName = "doc.SetGlobalParameter"
3792: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3793: stepName = "helpers.BodyVolume"
3794: volume11 = BodyVolume(doc)
3795: stepName = "doc.Models.AddBaseTab"
3796: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3797: stepName = "helpers.CheckFeature"
3798: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3799: stepName = "helpers.EdgeAt"
3800: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3801: stepName = "helpers.FlangeDiagnostic"
3802: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.025, 0.001, 0.44, 1.5707963267948966)
3803: stepName = "helpers.BodyVolume"
3804: volume15 = BodyVolume(doc)
3805: stepName = "model.Flanges.Add"
3806: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.025, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3807: stepName = "helpers.CheckFeature"
3808: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02c"
3810: stepName = "helpers.BasePlane"
3811: plane1 = BasePlane(doc, "XY")
3812: stepName = "doc.ProfileSets.Add"
3813: ps2 = doc.ProfileSets.Add()
3814: stepName = "ps2.Profiles.Add"
3815: profile3 = ps2.Profiles.Add(plane1)
3816: stepName = "profile3.Lines2d.AddBy2Points"
3817: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3818: stepName = "profile3.Lines2d.AddBy2Points"
3819: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3820: stepName = "profile3.Lines2d.AddBy2Points"
3821: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3822: stepName = "profile3.Lines2d.AddBy2Points"
3823: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3824: stepName = "profile3.Relations2d.AddKeypoint"
3825: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3826: stepName = "profile3.Relations2d.AddKeypoint"
3827: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3828: stepName = "profile3.Relations2d.AddKeypoint"
3829: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3830: stepName = "profile3.Relations2d.AddKeypoint"
3831: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3832: stepName = "profile3.Relations2d.AddFix"
3833: profile3.Relations2d.AddFix(line4)
3834: stepName = "profile3.Relations2d.AddFix"
3835: profile3.Relations2d.AddFix(line6)
3836: stepName = "profile3.Dimensions.Constraint"
3837: profile3.Dimensions.Constraint = False
3838: stepName = "profile3.Dimensions.AddLength"
3839: dimension8 = profile3.Dimensions.AddLength(line4)
3840: stepName = "profile3.Dimensions.AddLength"
3841: dimension9 = profile3.Dimensions.AddLength(line5)
3842: stepName = "profile3.End"
3843: validation10 = profile3.[End](12)
3844: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3845: stepName = "profile3.Visible"
3846: profile3.Visible = False
3847: stepName = "doc.SetGlobalParameter"
3848: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3849: stepName = "doc.SetGlobalParameter"
3850: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3851: stepName = "doc.SetGlobalParameter"
3852: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3853: stepName = "helpers.BodyVolume"
3854: volume11 = BodyVolume(doc)
3855: stepName = "doc.Models.AddBaseTab"
3856: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3857: stepName = "helpers.CheckFeature"
3858: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3859: stepName = "helpers.EdgeAt"
3860: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3861: stepName = "helpers.FlangeDiagnostic"
3862: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.0471975511965976)
3863: stepName = "helpers.BodyVolume"
3864: volume15 = BodyVolume(doc)
3865: stepName = "model.Flanges.Add"
3866: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3867: stepName = "helpers.CheckFeature"
3868: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02d"
3870: stepName = "helpers.BasePlane"
3871: plane1 = BasePlane(doc, "XY")
3872: stepName = "doc.ProfileSets.Add"
3873: ps2 = doc.ProfileSets.Add()
3874: stepName = "ps2.Profiles.Add"
3875: profile3 = ps2.Profiles.Add(plane1)
3876: stepName = "profile3.Lines2d.AddBy2Points"
3877: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3878: stepName = "profile3.Lines2d.AddBy2Points"
3879: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3880: stepName = "profile3.Lines2d.AddBy2Points"
3881: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3882: stepName = "profile3.Lines2d.AddBy2Points"
3883: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3884: stepName = "profile3.Relations2d.AddKeypoint"
3885: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3886: stepName = "profile3.Relations2d.AddKeypoint"
3887: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3888: stepName = "profile3.Relations2d.AddKeypoint"
3889: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3890: stepName = "profile3.Relations2d.AddKeypoint"
3891: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3892: stepName = "profile3.Relations2d.AddFix"
3893: profile3.Relations2d.AddFix(line4)
3894: stepName = "profile3.Relations2d.AddFix"
3895: profile3.Relations2d.AddFix(line6)
3896: stepName = "profile3.Dimensions.Constraint"
3897: profile3.Dimensions.Constraint = False
3898: stepName = "profile3.Dimensions.AddLength"
3899: dimension8 = profile3.Dimensions.AddLength(line4)
3900: stepName = "profile3.Dimensions.AddLength"
3901: dimension9 = profile3.Dimensions.AddLength(line5)
3902: stepName = "profile3.End"
3903: validation10 = profile3.[End](12)
3904: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3905: stepName = "profile3.Visible"
3906: profile3.Visible = False
3907: stepName = "doc.SetGlobalParameter"
3908: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3909: stepName = "doc.SetGlobalParameter"
3910: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3911: stepName = "doc.SetGlobalParameter"
3912: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3913: stepName = "helpers.BodyVolume"
3914: volume11 = BodyVolume(doc)
3915: stepName = "doc.Models.AddBaseTab"
3916: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3917: stepName = "helpers.CheckFeature"
3918: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3919: stepName = "helpers.EdgeAt"
3920: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3921: stepName = "helpers.FlangeDiagnostic"
3922: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
3923: stepName = "helpers.BodyVolume"
3924: volume15 = BodyVolume(doc)
3925: stepName = "model.Flanges.Add"
3926: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, ApiConstant("FeaturePropertyConstants", "igLeft"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3927: stepName = "helpers.CheckFeature"
3928: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02e"
3930: stepName = "helpers.BasePlane"
3931: plane1 = BasePlane(doc, "XY")
3932: stepName = "doc.ProfileSets.Add"
3933: ps2 = doc.ProfileSets.Add()
3934: stepName = "ps2.Profiles.Add"
3935: profile3 = ps2.Profiles.Add(plane1)
3936: stepName = "profile3.Lines2d.AddBy2Points"
3937: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3938: stepName = "profile3.Lines2d.AddBy2Points"
3939: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3940: stepName = "profile3.Lines2d.AddBy2Points"
3941: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3942: stepName = "profile3.Lines2d.AddBy2Points"
3943: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3944: stepName = "profile3.Relations2d.AddKeypoint"
3945: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3946: stepName = "profile3.Relations2d.AddKeypoint"
3947: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3948: stepName = "profile3.Relations2d.AddKeypoint"
3949: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3950: stepName = "profile3.Relations2d.AddKeypoint"
3951: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3952: stepName = "profile3.Relations2d.AddFix"
3953: profile3.Relations2d.AddFix(line4)
3954: stepName = "profile3.Relations2d.AddFix"
3955: profile3.Relations2d.AddFix(line6)
3956: stepName = "profile3.Dimensions.Constraint"
3957: profile3.Dimensions.Constraint = False
3958: stepName = "profile3.Dimensions.AddLength"
3959: dimension8 = profile3.Dimensions.AddLength(line4)
3960: stepName = "profile3.Dimensions.AddLength"
3961: dimension9 = profile3.Dimensions.AddLength(line5)
3962: stepName = "profile3.End"
3963: validation10 = profile3.[End](12)
3964: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3965: stepName = "profile3.Visible"
3966: profile3.Visible = False
3967: stepName = "doc.SetGlobalParameter"
3968: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3969: stepName = "doc.SetGlobalParameter"
3970: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3971: stepName = "doc.SetGlobalParameter"
3972: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3973: stepName = "helpers.BodyVolume"
3974: volume11 = BodyVolume(doc)
3975: stepName = "doc.Models.AddBaseTab"
3976: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3977: stepName = "helpers.CheckFeature"
3978: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3979: stepName = "helpers.EdgeAt"
3980: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3981: stepName = "helpers.FlangeDiagnostic"
3982: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
3983: stepName = "helpers.BodyVolume"
3984: volume15 = BodyVolume(doc)
3985: stepName = "model.Flanges.Add"
3986: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
3987: stepName = "helpers.CheckFeature"
3988: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
            Case "S02f"
3990: stepName = "helpers.BasePlane"
3991: plane1 = BasePlane(doc, "XY")
3992: stepName = "doc.ProfileSets.Add"
3993: ps2 = doc.ProfileSets.Add()
3994: stepName = "ps2.Profiles.Add"
3995: profile3 = ps2.Profiles.Add(plane1)
3996: stepName = "profile3.Lines2d.AddBy2Points"
3997: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3998: stepName = "profile3.Lines2d.AddBy2Points"
3999: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4000: stepName = "profile3.Lines2d.AddBy2Points"
4001: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4002: stepName = "profile3.Lines2d.AddBy2Points"
4003: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4004: stepName = "profile3.Relations2d.AddKeypoint"
4005: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4006: stepName = "profile3.Relations2d.AddKeypoint"
4007: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4008: stepName = "profile3.Relations2d.AddKeypoint"
4009: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4010: stepName = "profile3.Relations2d.AddKeypoint"
4011: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4012: stepName = "profile3.Relations2d.AddFix"
4013: profile3.Relations2d.AddFix(line4)
4014: stepName = "profile3.Relations2d.AddFix"
4015: profile3.Relations2d.AddFix(line6)
4016: stepName = "profile3.Dimensions.Constraint"
4017: profile3.Dimensions.Constraint = False
4018: stepName = "profile3.Dimensions.AddLength"
4019: dimension8 = profile3.Dimensions.AddLength(line4)
4020: stepName = "profile3.Dimensions.AddLength"
4021: dimension9 = profile3.Dimensions.AddLength(line5)
4022: stepName = "profile3.End"
4023: validation10 = profile3.[End](12)
4024: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4025: stepName = "profile3.Visible"
4026: profile3.Visible = False
4027: stepName = "doc.SetGlobalParameter"
4028: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4029: stepName = "doc.SetGlobalParameter"
4030: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4031: stepName = "doc.SetGlobalParameter"
4032: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4033: stepName = "helpers.BodyVolume"
4034: volume11 = BodyVolume(doc)
4035: stepName = "doc.Models.AddBaseTab"
4036: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4037: stepName = "helpers.CheckFeature"
4038: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4039: stepName = "helpers.EdgeAt"
4040: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4041: stepName = "helpers.FlangeDiagnostic"
4042: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4043: stepName = "helpers.BodyVolume"
4044: volume15 = BodyVolume(doc)
4045: stepName = "model.Flanges.Add"
4046: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeStartFromEndEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4047: stepName = "helpers.CheckFeature"
4048: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4049: stepName = "helpers.PartialFlange"
4050: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
4052: stepName = "helpers.BasePlane"
4053: plane1 = BasePlane(doc, "XY")
4054: stepName = "doc.ProfileSets.Add"
4055: ps2 = doc.ProfileSets.Add()
4056: stepName = "ps2.Profiles.Add"
4057: profile3 = ps2.Profiles.Add(plane1)
4058: stepName = "profile3.Lines2d.AddBy2Points"
4059: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4060: stepName = "profile3.Lines2d.AddBy2Points"
4061: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4062: stepName = "profile3.Lines2d.AddBy2Points"
4063: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4064: stepName = "profile3.Lines2d.AddBy2Points"
4065: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4066: stepName = "profile3.Relations2d.AddKeypoint"
4067: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4068: stepName = "profile3.Relations2d.AddKeypoint"
4069: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4070: stepName = "profile3.Relations2d.AddKeypoint"
4071: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4072: stepName = "profile3.Relations2d.AddKeypoint"
4073: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4074: stepName = "profile3.Relations2d.AddFix"
4075: profile3.Relations2d.AddFix(line4)
4076: stepName = "profile3.Relations2d.AddFix"
4077: profile3.Relations2d.AddFix(line6)
4078: stepName = "profile3.Dimensions.Constraint"
4079: profile3.Dimensions.Constraint = False
4080: stepName = "profile3.Dimensions.AddLength"
4081: dimension8 = profile3.Dimensions.AddLength(line4)
4082: stepName = "profile3.Dimensions.AddLength"
4083: dimension9 = profile3.Dimensions.AddLength(line5)
4084: stepName = "profile3.End"
4085: validation10 = profile3.[End](12)
4086: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4087: stepName = "profile3.Visible"
4088: profile3.Visible = False
4089: stepName = "doc.SetGlobalParameter"
4090: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4091: stepName = "doc.SetGlobalParameter"
4092: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4093: stepName = "doc.SetGlobalParameter"
4094: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4095: stepName = "helpers.BodyVolume"
4096: volume11 = BodyVolume(doc)
4097: stepName = "doc.Models.AddBaseTab"
4098: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4099: stepName = "helpers.CheckFeature"
4100: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4101: stepName = "helpers.EdgeAt"
4102: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4103: stepName = "helpers.FlangeDiagnostic"
4104: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4105: stepName = "helpers.BodyVolume"
4106: volume15 = BodyVolume(doc)
4107: stepName = "model.Flanges.Add"
4108: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFromBothEndsOfEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4109: stepName = "helpers.CheckFeature"
4110: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4111: stepName = "helpers.PartialFlange"
4112: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
4114: stepName = "helpers.BasePlane"
4115: plane1 = BasePlane(doc, "XY")
4116: stepName = "doc.ProfileSets.Add"
4117: ps2 = doc.ProfileSets.Add()
4118: stepName = "ps2.Profiles.Add"
4119: profile3 = ps2.Profiles.Add(plane1)
4120: stepName = "profile3.Lines2d.AddBy2Points"
4121: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4122: stepName = "profile3.Lines2d.AddBy2Points"
4123: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4124: stepName = "profile3.Lines2d.AddBy2Points"
4125: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4126: stepName = "profile3.Lines2d.AddBy2Points"
4127: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4128: stepName = "profile3.Relations2d.AddKeypoint"
4129: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4130: stepName = "profile3.Relations2d.AddKeypoint"
4131: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4132: stepName = "profile3.Relations2d.AddKeypoint"
4133: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4134: stepName = "profile3.Relations2d.AddKeypoint"
4135: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4136: stepName = "profile3.Relations2d.AddFix"
4137: profile3.Relations2d.AddFix(line4)
4138: stepName = "profile3.Relations2d.AddFix"
4139: profile3.Relations2d.AddFix(line6)
4140: stepName = "profile3.Dimensions.Constraint"
4141: profile3.Dimensions.Constraint = False
4142: stepName = "profile3.Dimensions.AddLength"
4143: dimension8 = profile3.Dimensions.AddLength(line4)
4144: stepName = "profile3.Dimensions.AddLength"
4145: dimension9 = profile3.Dimensions.AddLength(line5)
4146: stepName = "profile3.End"
4147: validation10 = profile3.[End](12)
4148: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4149: stepName = "profile3.Visible"
4150: profile3.Visible = False
4151: stepName = "doc.SetGlobalParameter"
4152: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4153: stepName = "doc.SetGlobalParameter"
4154: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4155: stepName = "doc.SetGlobalParameter"
4156: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4157: stepName = "helpers.BodyVolume"
4158: volume11 = BodyVolume(doc)
4159: stepName = "doc.Models.AddBaseTab"
4160: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4161: stepName = "helpers.CheckFeature"
4162: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4163: stepName = "helpers.EdgeAt"
4164: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4165: stepName = "helpers.FlangeDiagnostic"
4166: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4167: stepName = "helpers.BodyVolume"
4168: volume15 = BodyVolume(doc)
4169: stepName = "model.Flanges.Add"
4170: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4171: stepName = "helpers.CheckFeature"
4172: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4173: stepName = "helpers.FlangeRelief"
4174: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
4176: stepName = "helpers.BasePlane"
4177: plane1 = BasePlane(doc, "XY")
4178: stepName = "doc.ProfileSets.Add"
4179: ps2 = doc.ProfileSets.Add()
4180: stepName = "ps2.Profiles.Add"
4181: profile3 = ps2.Profiles.Add(plane1)
4182: stepName = "profile3.Lines2d.AddBy2Points"
4183: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4184: stepName = "profile3.Lines2d.AddBy2Points"
4185: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4186: stepName = "profile3.Lines2d.AddBy2Points"
4187: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4188: stepName = "profile3.Lines2d.AddBy2Points"
4189: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4190: stepName = "profile3.Relations2d.AddKeypoint"
4191: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4192: stepName = "profile3.Relations2d.AddKeypoint"
4193: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4194: stepName = "profile3.Relations2d.AddKeypoint"
4195: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4196: stepName = "profile3.Relations2d.AddKeypoint"
4197: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4198: stepName = "profile3.Relations2d.AddFix"
4199: profile3.Relations2d.AddFix(line4)
4200: stepName = "profile3.Relations2d.AddFix"
4201: profile3.Relations2d.AddFix(line6)
4202: stepName = "profile3.Dimensions.Constraint"
4203: profile3.Dimensions.Constraint = False
4204: stepName = "profile3.Dimensions.AddLength"
4205: dimension8 = profile3.Dimensions.AddLength(line4)
4206: stepName = "profile3.Dimensions.AddLength"
4207: dimension9 = profile3.Dimensions.AddLength(line5)
4208: stepName = "profile3.End"
4209: validation10 = profile3.[End](12)
4210: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4211: stepName = "profile3.Visible"
4212: profile3.Visible = False
4213: stepName = "doc.SetGlobalParameter"
4214: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4215: stepName = "doc.SetGlobalParameter"
4216: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4217: stepName = "doc.SetGlobalParameter"
4218: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4219: stepName = "helpers.BodyVolume"
4220: volume11 = BodyVolume(doc)
4221: stepName = "doc.Models.AddBaseTab"
4222: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4223: stepName = "helpers.CheckFeature"
4224: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4225: stepName = "helpers.BodyVolume"
4226: volume12 = BodyVolume(doc)
4227: stepName = "helpers.MultiFlange"
4228: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4229: stepName = "helpers.CheckFeature"
4230: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
4232: stepName = "helpers.BasePlane"
4233: plane1 = BasePlane(doc, "XY")
4234: stepName = "doc.ProfileSets.Add"
4235: ps2 = doc.ProfileSets.Add()
4236: stepName = "ps2.Profiles.Add"
4237: profile3 = ps2.Profiles.Add(plane1)
4238: stepName = "profile3.Lines2d.AddBy2Points"
4239: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4240: stepName = "profile3.Lines2d.AddBy2Points"
4241: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4242: stepName = "profile3.Lines2d.AddBy2Points"
4243: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4244: stepName = "profile3.Lines2d.AddBy2Points"
4245: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4246: stepName = "profile3.Relations2d.AddKeypoint"
4247: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4248: stepName = "profile3.Relations2d.AddKeypoint"
4249: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4250: stepName = "profile3.Relations2d.AddKeypoint"
4251: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4252: stepName = "profile3.Relations2d.AddKeypoint"
4253: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4254: stepName = "profile3.Relations2d.AddFix"
4255: profile3.Relations2d.AddFix(line4)
4256: stepName = "profile3.Relations2d.AddFix"
4257: profile3.Relations2d.AddFix(line6)
4258: stepName = "profile3.Dimensions.Constraint"
4259: profile3.Dimensions.Constraint = False
4260: stepName = "profile3.Dimensions.AddLength"
4261: dimension8 = profile3.Dimensions.AddLength(line4)
4262: stepName = "profile3.Dimensions.AddLength"
4263: dimension9 = profile3.Dimensions.AddLength(line5)
4264: stepName = "profile3.End"
4265: validation10 = profile3.[End](12)
4266: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4267: stepName = "profile3.Visible"
4268: profile3.Visible = False
4269: stepName = "doc.SetGlobalParameter"
4270: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4271: stepName = "doc.SetGlobalParameter"
4272: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4273: stepName = "doc.SetGlobalParameter"
4274: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4275: stepName = "helpers.BodyVolume"
4276: volume11 = BodyVolume(doc)
4277: stepName = "doc.Models.AddBaseTab"
4278: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4279: stepName = "helpers.CheckFeature"
4280: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4281: stepName = "helpers.BodyVolume"
4282: volume12 = BodyVolume(doc)
4283: stepName = "helpers.MultiFlange"
4284: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4285: stepName = "helpers.CheckFeature"
4286: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
4288: stepName = "helpers.BasePlane"
4289: plane1 = BasePlane(doc, "XY")
4290: stepName = "doc.ProfileSets.Add"
4291: ps2 = doc.ProfileSets.Add()
4292: stepName = "ps2.Profiles.Add"
4293: profile3 = ps2.Profiles.Add(plane1)
4294: stepName = "profile3.Lines2d.AddBy2Points"
4295: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4296: stepName = "profile3.Lines2d.AddBy2Points"
4297: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4298: stepName = "profile3.Lines2d.AddBy2Points"
4299: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4300: stepName = "profile3.Lines2d.AddBy2Points"
4301: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4302: stepName = "profile3.Relations2d.AddKeypoint"
4303: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4304: stepName = "profile3.Relations2d.AddKeypoint"
4305: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4306: stepName = "profile3.Relations2d.AddKeypoint"
4307: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4308: stepName = "profile3.Relations2d.AddKeypoint"
4309: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4310: stepName = "profile3.Relations2d.AddFix"
4311: profile3.Relations2d.AddFix(line4)
4312: stepName = "profile3.Relations2d.AddFix"
4313: profile3.Relations2d.AddFix(line6)
4314: stepName = "profile3.Dimensions.Constraint"
4315: profile3.Dimensions.Constraint = False
4316: stepName = "profile3.Dimensions.AddLength"
4317: dimension8 = profile3.Dimensions.AddLength(line4)
4318: stepName = "profile3.Dimensions.AddLength"
4319: dimension9 = profile3.Dimensions.AddLength(line5)
4320: stepName = "profile3.End"
4321: validation10 = profile3.[End](12)
4322: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4323: stepName = "profile3.Visible"
4324: profile3.Visible = False
4325: stepName = "doc.SetGlobalParameter"
4326: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4327: stepName = "doc.SetGlobalParameter"
4328: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4329: stepName = "doc.SetGlobalParameter"
4330: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4331: stepName = "helpers.BodyVolume"
4332: volume11 = BodyVolume(doc)
4333: stepName = "doc.Models.AddBaseTab"
4334: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4335: stepName = "helpers.CheckFeature"
4336: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4337: stepName = "helpers.BodyVolume"
4338: volume12 = BodyVolume(doc)
4339: stepName = "helpers.MultiFlange"
4340: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4341: stepName = "helpers.CheckFeature"
4342: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
4344: stepName = "helpers.BasePlane"
4345: plane1 = BasePlane(doc, "XY")
4346: stepName = "doc.ProfileSets.Add"
4347: ps2 = doc.ProfileSets.Add()
4348: stepName = "ps2.Profiles.Add"
4349: profile3 = ps2.Profiles.Add(plane1)
4350: stepName = "profile3.Lines2d.AddBy2Points"
4351: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4352: stepName = "profile3.Lines2d.AddBy2Points"
4353: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4354: stepName = "profile3.Lines2d.AddBy2Points"
4355: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4356: stepName = "profile3.Lines2d.AddBy2Points"
4357: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4358: stepName = "profile3.Relations2d.AddKeypoint"
4359: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4360: stepName = "profile3.Relations2d.AddKeypoint"
4361: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4362: stepName = "profile3.Relations2d.AddKeypoint"
4363: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4364: stepName = "profile3.Relations2d.AddKeypoint"
4365: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4366: stepName = "profile3.Relations2d.AddFix"
4367: profile3.Relations2d.AddFix(line4)
4368: stepName = "profile3.Relations2d.AddFix"
4369: profile3.Relations2d.AddFix(line6)
4370: stepName = "profile3.Dimensions.Constraint"
4371: profile3.Dimensions.Constraint = False
4372: stepName = "profile3.Dimensions.AddLength"
4373: dimension8 = profile3.Dimensions.AddLength(line4)
4374: stepName = "profile3.Dimensions.AddLength"
4375: dimension9 = profile3.Dimensions.AddLength(line5)
4376: stepName = "profile3.End"
4377: validation10 = profile3.[End](12)
4378: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4379: stepName = "profile3.Visible"
4380: profile3.Visible = False
4381: stepName = "doc.SetGlobalParameter"
4382: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4383: stepName = "doc.SetGlobalParameter"
4384: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4385: stepName = "doc.SetGlobalParameter"
4386: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4387: stepName = "helpers.BodyVolume"
4388: volume11 = BodyVolume(doc)
4389: stepName = "doc.Models.AddBaseTab"
4390: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4391: stepName = "helpers.CheckFeature"
4392: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4393: stepName = "helpers.BodyVolume"
4394: volume12 = BodyVolume(doc)
4395: stepName = "helpers.MultiFlange"
4396: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4397: stepName = "helpers.CheckFeature"
4398: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
4400: stepName = "helpers.BasePlane"
4401: plane1 = BasePlane(doc, "XY")
4402: stepName = "doc.ProfileSets.Add"
4403: ps2 = doc.ProfileSets.Add()
4404: stepName = "ps2.Profiles.Add"
4405: profile3 = ps2.Profiles.Add(plane1)
4406: stepName = "profile3.Lines2d.AddBy2Points"
4407: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4408: stepName = "profile3.Lines2d.AddBy2Points"
4409: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4410: stepName = "profile3.Lines2d.AddBy2Points"
4411: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4412: stepName = "profile3.Lines2d.AddBy2Points"
4413: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4414: stepName = "profile3.Relations2d.AddKeypoint"
4415: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4416: stepName = "profile3.Relations2d.AddKeypoint"
4417: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4418: stepName = "profile3.Relations2d.AddKeypoint"
4419: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4420: stepName = "profile3.Relations2d.AddKeypoint"
4421: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4422: stepName = "profile3.Relations2d.AddFix"
4423: profile3.Relations2d.AddFix(line4)
4424: stepName = "profile3.Relations2d.AddFix"
4425: profile3.Relations2d.AddFix(line6)
4426: stepName = "profile3.Dimensions.Constraint"
4427: profile3.Dimensions.Constraint = False
4428: stepName = "profile3.Dimensions.AddLength"
4429: dimension8 = profile3.Dimensions.AddLength(line4)
4430: stepName = "profile3.Dimensions.AddLength"
4431: dimension9 = profile3.Dimensions.AddLength(line5)
4432: stepName = "profile3.End"
4433: validation10 = profile3.[End](12)
4434: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4435: stepName = "profile3.Visible"
4436: profile3.Visible = False
4437: stepName = "doc.SetGlobalParameter"
4438: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4439: stepName = "doc.SetGlobalParameter"
4440: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4441: stepName = "doc.SetGlobalParameter"
4442: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4443: stepName = "helpers.BodyVolume"
4444: volume11 = BodyVolume(doc)
4445: stepName = "doc.Models.AddBaseTab"
4446: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4447: stepName = "helpers.CheckFeature"
4448: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4449: stepName = "helpers.BodyVolume"
4450: volume12 = BodyVolume(doc)
4451: stepName = "helpers.MultiFlange"
4452: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
4453: stepName = "helpers.CheckFeature"
4454: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
4456: stepName = "helpers.BasePlane"
4457: plane1 = BasePlane(doc, "XY")
4458: stepName = "doc.ProfileSets.Add"
4459: ps2 = doc.ProfileSets.Add()
4460: stepName = "ps2.Profiles.Add"
4461: profile3 = ps2.Profiles.Add(plane1)
4462: stepName = "profile3.Lines2d.AddBy2Points"
4463: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4464: stepName = "profile3.Lines2d.AddBy2Points"
4465: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4466: stepName = "profile3.Lines2d.AddBy2Points"
4467: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4468: stepName = "profile3.Lines2d.AddBy2Points"
4469: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4470: stepName = "profile3.Relations2d.AddKeypoint"
4471: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4472: stepName = "profile3.Relations2d.AddKeypoint"
4473: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4474: stepName = "profile3.Relations2d.AddKeypoint"
4475: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4476: stepName = "profile3.Relations2d.AddKeypoint"
4477: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4478: stepName = "profile3.Relations2d.AddFix"
4479: profile3.Relations2d.AddFix(line4)
4480: stepName = "profile3.Relations2d.AddFix"
4481: profile3.Relations2d.AddFix(line6)
4482: stepName = "profile3.Dimensions.Constraint"
4483: profile3.Dimensions.Constraint = False
4484: stepName = "profile3.Dimensions.AddLength"
4485: dimension8 = profile3.Dimensions.AddLength(line4)
4486: stepName = "profile3.Dimensions.AddLength"
4487: dimension9 = profile3.Dimensions.AddLength(line5)
4488: stepName = "profile3.End"
4489: validation10 = profile3.[End](12)
4490: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4491: stepName = "profile3.Visible"
4492: profile3.Visible = False
4493: stepName = "doc.SetGlobalParameter"
4494: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4495: stepName = "doc.SetGlobalParameter"
4496: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4497: stepName = "doc.SetGlobalParameter"
4498: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4499: stepName = "helpers.BodyVolume"
4500: volume11 = BodyVolume(doc)
4501: stepName = "doc.Models.AddBaseTab"
4502: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4503: stepName = "helpers.CheckFeature"
4504: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4505: stepName = "helpers.EdgeAt"
4506: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4507: stepName = "helpers.FlangeDiagnostic"
4508: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4509: stepName = "helpers.BodyVolume"
4510: volume15 = BodyVolume(doc)
4511: stepName = "model.Flanges.Add"
4512: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4513: stepName = "helpers.CheckFeature"
4514: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4515: stepName = "helpers.BodyVolume"
4516: volume16 = BodyVolume(doc)
4517: stepName = "helpers.MakeHem"
4518: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
4519: stepName = "helpers.CheckFeature"
4520: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
4522: stepName = "helpers.BasePlane"
4523: plane1 = BasePlane(doc, "XY")
4524: stepName = "doc.ProfileSets.Add"
4525: ps2 = doc.ProfileSets.Add()
4526: stepName = "ps2.Profiles.Add"
4527: profile3 = ps2.Profiles.Add(plane1)
4528: stepName = "profile3.Lines2d.AddBy2Points"
4529: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4530: stepName = "profile3.Lines2d.AddBy2Points"
4531: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4532: stepName = "profile3.Lines2d.AddBy2Points"
4533: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4534: stepName = "profile3.Lines2d.AddBy2Points"
4535: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4536: stepName = "profile3.Relations2d.AddKeypoint"
4537: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4538: stepName = "profile3.Relations2d.AddKeypoint"
4539: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4540: stepName = "profile3.Relations2d.AddKeypoint"
4541: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4542: stepName = "profile3.Relations2d.AddKeypoint"
4543: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4544: stepName = "profile3.Relations2d.AddFix"
4545: profile3.Relations2d.AddFix(line4)
4546: stepName = "profile3.Relations2d.AddFix"
4547: profile3.Relations2d.AddFix(line6)
4548: stepName = "profile3.Dimensions.Constraint"
4549: profile3.Dimensions.Constraint = False
4550: stepName = "profile3.Dimensions.AddLength"
4551: dimension8 = profile3.Dimensions.AddLength(line4)
4552: stepName = "profile3.Dimensions.AddLength"
4553: dimension9 = profile3.Dimensions.AddLength(line5)
4554: stepName = "profile3.End"
4555: validation10 = profile3.[End](12)
4556: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4557: stepName = "profile3.Visible"
4558: profile3.Visible = False
4559: stepName = "doc.SetGlobalParameter"
4560: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4561: stepName = "doc.SetGlobalParameter"
4562: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4563: stepName = "doc.SetGlobalParameter"
4564: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4565: stepName = "helpers.BodyVolume"
4566: volume11 = BodyVolume(doc)
4567: stepName = "doc.Models.AddBaseTab"
4568: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4569: stepName = "helpers.CheckFeature"
4570: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4571: stepName = "helpers.EdgeAt"
4572: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4573: stepName = "helpers.FlangeDiagnostic"
4574: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4575: stepName = "helpers.BodyVolume"
4576: volume15 = BodyVolume(doc)
4577: stepName = "model.Flanges.Add"
4578: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4579: stepName = "helpers.CheckFeature"
4580: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4581: stepName = "helpers.BodyVolume"
4582: volume16 = BodyVolume(doc)
4583: stepName = "helpers.MakeHem"
4584: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
4585: stepName = "helpers.CheckFeature"
4586: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
4588: stepName = "helpers.BasePlane"
4589: plane1 = BasePlane(doc, "XY")
4590: stepName = "doc.ProfileSets.Add"
4591: ps2 = doc.ProfileSets.Add()
4592: stepName = "ps2.Profiles.Add"
4593: profile3 = ps2.Profiles.Add(plane1)
4594: stepName = "profile3.Lines2d.AddBy2Points"
4595: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4596: stepName = "profile3.Lines2d.AddBy2Points"
4597: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4598: stepName = "profile3.Lines2d.AddBy2Points"
4599: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4600: stepName = "profile3.Lines2d.AddBy2Points"
4601: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4602: stepName = "profile3.Relations2d.AddKeypoint"
4603: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4604: stepName = "profile3.Relations2d.AddKeypoint"
4605: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4606: stepName = "profile3.Relations2d.AddKeypoint"
4607: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4608: stepName = "profile3.Relations2d.AddKeypoint"
4609: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4610: stepName = "profile3.Relations2d.AddFix"
4611: profile3.Relations2d.AddFix(line4)
4612: stepName = "profile3.Relations2d.AddFix"
4613: profile3.Relations2d.AddFix(line6)
4614: stepName = "profile3.Dimensions.Constraint"
4615: profile3.Dimensions.Constraint = False
4616: stepName = "profile3.Dimensions.AddLength"
4617: dimension8 = profile3.Dimensions.AddLength(line4)
4618: stepName = "profile3.Dimensions.AddLength"
4619: dimension9 = profile3.Dimensions.AddLength(line5)
4620: stepName = "profile3.End"
4621: validation10 = profile3.[End](12)
4622: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4623: stepName = "profile3.Visible"
4624: profile3.Visible = False
4625: stepName = "doc.SetGlobalParameter"
4626: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4627: stepName = "doc.SetGlobalParameter"
4628: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4629: stepName = "doc.SetGlobalParameter"
4630: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4631: stepName = "helpers.BodyVolume"
4632: volume11 = BodyVolume(doc)
4633: stepName = "doc.Models.AddBaseTab"
4634: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4635: stepName = "helpers.CheckFeature"
4636: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4637: stepName = "helpers.EdgeAt"
4638: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4639: stepName = "helpers.FlangeDiagnostic"
4640: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4641: stepName = "helpers.BodyVolume"
4642: volume15 = BodyVolume(doc)
4643: stepName = "model.Flanges.Add"
4644: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4645: stepName = "helpers.CheckFeature"
4646: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4647: stepName = "helpers.BodyVolume"
4648: volume16 = BodyVolume(doc)
4649: stepName = "helpers.MakeHem"
4650: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
4651: stepName = "helpers.CheckFeature"
4652: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
4654: stepName = "helpers.BasePlane"
4655: plane1 = BasePlane(doc, "XY")
4656: stepName = "doc.ProfileSets.Add"
4657: ps2 = doc.ProfileSets.Add()
4658: stepName = "ps2.Profiles.Add"
4659: profile3 = ps2.Profiles.Add(plane1)
4660: stepName = "profile3.Lines2d.AddBy2Points"
4661: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4662: stepName = "profile3.Lines2d.AddBy2Points"
4663: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4664: stepName = "profile3.Lines2d.AddBy2Points"
4665: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4666: stepName = "profile3.Lines2d.AddBy2Points"
4667: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4668: stepName = "profile3.Relations2d.AddKeypoint"
4669: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4670: stepName = "profile3.Relations2d.AddKeypoint"
4671: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4672: stepName = "profile3.Relations2d.AddKeypoint"
4673: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4674: stepName = "profile3.Relations2d.AddKeypoint"
4675: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4676: stepName = "profile3.Relations2d.AddFix"
4677: profile3.Relations2d.AddFix(line4)
4678: stepName = "profile3.Relations2d.AddFix"
4679: profile3.Relations2d.AddFix(line6)
4680: stepName = "profile3.Dimensions.Constraint"
4681: profile3.Dimensions.Constraint = False
4682: stepName = "profile3.Dimensions.AddLength"
4683: dimension8 = profile3.Dimensions.AddLength(line4)
4684: stepName = "profile3.Dimensions.AddLength"
4685: dimension9 = profile3.Dimensions.AddLength(line5)
4686: stepName = "profile3.End"
4687: validation10 = profile3.[End](12)
4688: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4689: stepName = "profile3.Visible"
4690: profile3.Visible = False
4691: stepName = "doc.SetGlobalParameter"
4692: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4693: stepName = "doc.SetGlobalParameter"
4694: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4695: stepName = "doc.SetGlobalParameter"
4696: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4697: stepName = "helpers.BodyVolume"
4698: volume11 = BodyVolume(doc)
4699: stepName = "doc.Models.AddBaseTab"
4700: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4701: stepName = "helpers.CheckFeature"
4702: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4703: stepName = "helpers.EdgeAt"
4704: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4705: stepName = "helpers.FlangeDiagnostic"
4706: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4707: stepName = "helpers.BodyVolume"
4708: volume15 = BodyVolume(doc)
4709: stepName = "model.Flanges.Add"
4710: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4711: stepName = "helpers.CheckFeature"
4712: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4713: stepName = "helpers.BodyVolume"
4714: volume16 = BodyVolume(doc)
4715: stepName = "helpers.MakeHem"
4716: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
4717: stepName = "helpers.CheckFeature"
4718: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
4720: stepName = "helpers.BasePlane"
4721: plane1 = BasePlane(doc, "XY")
4722: stepName = "doc.ProfileSets.Add"
4723: ps2 = doc.ProfileSets.Add()
4724: stepName = "ps2.Profiles.Add"
4725: profile3 = ps2.Profiles.Add(plane1)
4726: stepName = "profile3.Lines2d.AddBy2Points"
4727: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4728: stepName = "profile3.Lines2d.AddBy2Points"
4729: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4730: stepName = "profile3.Lines2d.AddBy2Points"
4731: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4732: stepName = "profile3.Lines2d.AddBy2Points"
4733: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4734: stepName = "profile3.Relations2d.AddKeypoint"
4735: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4736: stepName = "profile3.Relations2d.AddKeypoint"
4737: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4738: stepName = "profile3.Relations2d.AddKeypoint"
4739: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4740: stepName = "profile3.Relations2d.AddKeypoint"
4741: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4742: stepName = "profile3.Relations2d.AddFix"
4743: profile3.Relations2d.AddFix(line4)
4744: stepName = "profile3.Relations2d.AddFix"
4745: profile3.Relations2d.AddFix(line6)
4746: stepName = "profile3.Dimensions.Constraint"
4747: profile3.Dimensions.Constraint = False
4748: stepName = "profile3.Dimensions.AddLength"
4749: dimension8 = profile3.Dimensions.AddLength(line4)
4750: stepName = "profile3.Dimensions.AddLength"
4751: dimension9 = profile3.Dimensions.AddLength(line5)
4752: stepName = "profile3.End"
4753: validation10 = profile3.[End](12)
4754: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4755: stepName = "profile3.Visible"
4756: profile3.Visible = False
4757: stepName = "doc.SetGlobalParameter"
4758: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4759: stepName = "doc.SetGlobalParameter"
4760: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4761: stepName = "doc.SetGlobalParameter"
4762: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4763: stepName = "helpers.BodyVolume"
4764: volume11 = BodyVolume(doc)
4765: stepName = "doc.Models.AddBaseTab"
4766: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4767: stepName = "helpers.CheckFeature"
4768: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4769: stepName = "helpers.EdgeAt"
4770: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4771: stepName = "helpers.FlangeDiagnostic"
4772: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4773: stepName = "helpers.BodyVolume"
4774: volume15 = BodyVolume(doc)
4775: stepName = "model.Flanges.Add"
4776: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4777: stepName = "helpers.CheckFeature"
4778: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4779: stepName = "helpers.BodyVolume"
4780: volume16 = BodyVolume(doc)
4781: stepName = "helpers.MakeHem"
4782: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
4783: stepName = "helpers.CheckFeature"
4784: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
4786: stepName = "helpers.BasePlane"
4787: plane1 = BasePlane(doc, "XY")
4788: stepName = "doc.ProfileSets.Add"
4789: ps2 = doc.ProfileSets.Add()
4790: stepName = "ps2.Profiles.Add"
4791: profile3 = ps2.Profiles.Add(plane1)
4792: stepName = "profile3.Lines2d.AddBy2Points"
4793: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4794: stepName = "profile3.Lines2d.AddBy2Points"
4795: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4796: stepName = "profile3.Lines2d.AddBy2Points"
4797: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4798: stepName = "profile3.Lines2d.AddBy2Points"
4799: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4800: stepName = "profile3.Relations2d.AddKeypoint"
4801: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4802: stepName = "profile3.Relations2d.AddKeypoint"
4803: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4804: stepName = "profile3.Relations2d.AddKeypoint"
4805: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4806: stepName = "profile3.Relations2d.AddKeypoint"
4807: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4808: stepName = "profile3.Relations2d.AddFix"
4809: profile3.Relations2d.AddFix(line4)
4810: stepName = "profile3.Relations2d.AddFix"
4811: profile3.Relations2d.AddFix(line6)
4812: stepName = "profile3.Dimensions.Constraint"
4813: profile3.Dimensions.Constraint = False
4814: stepName = "profile3.Dimensions.AddLength"
4815: dimension8 = profile3.Dimensions.AddLength(line4)
4816: stepName = "profile3.Dimensions.AddLength"
4817: dimension9 = profile3.Dimensions.AddLength(line5)
4818: stepName = "profile3.End"
4819: validation10 = profile3.[End](12)
4820: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4821: stepName = "profile3.Visible"
4822: profile3.Visible = False
4823: stepName = "doc.SetGlobalParameter"
4824: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4825: stepName = "doc.SetGlobalParameter"
4826: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4827: stepName = "doc.SetGlobalParameter"
4828: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4829: stepName = "helpers.BodyVolume"
4830: volume11 = BodyVolume(doc)
4831: stepName = "doc.Models.AddBaseTab"
4832: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4833: stepName = "helpers.CheckFeature"
4834: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4835: stepName = "helpers.EdgeAt"
4836: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4837: stepName = "helpers.FlangeDiagnostic"
4838: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4839: stepName = "helpers.BodyVolume"
4840: volume15 = BodyVolume(doc)
4841: stepName = "model.Flanges.Add"
4842: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4843: stepName = "helpers.CheckFeature"
4844: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4845: stepName = "helpers.BodyVolume"
4846: volume16 = BodyVolume(doc)
4847: stepName = "helpers.MakeHem"
4848: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
4849: stepName = "helpers.CheckFeature"
4850: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
4852: stepName = "helpers.BasePlane"
4853: plane1 = BasePlane(doc, "XY")
4854: stepName = "doc.ProfileSets.Add"
4855: ps2 = doc.ProfileSets.Add()
4856: stepName = "ps2.Profiles.Add"
4857: profile3 = ps2.Profiles.Add(plane1)
4858: stepName = "profile3.Lines2d.AddBy2Points"
4859: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4860: stepName = "profile3.Lines2d.AddBy2Points"
4861: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4862: stepName = "profile3.Lines2d.AddBy2Points"
4863: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4864: stepName = "profile3.Lines2d.AddBy2Points"
4865: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4866: stepName = "profile3.Relations2d.AddKeypoint"
4867: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4868: stepName = "profile3.Relations2d.AddKeypoint"
4869: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4870: stepName = "profile3.Relations2d.AddKeypoint"
4871: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4872: stepName = "profile3.Relations2d.AddKeypoint"
4873: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4874: stepName = "profile3.Relations2d.AddFix"
4875: profile3.Relations2d.AddFix(line4)
4876: stepName = "profile3.Relations2d.AddFix"
4877: profile3.Relations2d.AddFix(line6)
4878: stepName = "profile3.Dimensions.Constraint"
4879: profile3.Dimensions.Constraint = False
4880: stepName = "profile3.Dimensions.AddLength"
4881: dimension8 = profile3.Dimensions.AddLength(line4)
4882: stepName = "profile3.Dimensions.AddLength"
4883: dimension9 = profile3.Dimensions.AddLength(line5)
4884: stepName = "profile3.End"
4885: validation10 = profile3.[End](12)
4886: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4887: stepName = "profile3.Visible"
4888: profile3.Visible = False
4889: stepName = "doc.SetGlobalParameter"
4890: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4891: stepName = "doc.SetGlobalParameter"
4892: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4893: stepName = "doc.SetGlobalParameter"
4894: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4895: stepName = "helpers.BodyVolume"
4896: volume11 = BodyVolume(doc)
4897: stepName = "doc.Models.AddBaseTab"
4898: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4899: stepName = "helpers.CheckFeature"
4900: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4901: stepName = "helpers.EdgeAt"
4902: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4903: stepName = "helpers.FlangeDiagnostic"
4904: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
4905: stepName = "helpers.BodyVolume"
4906: volume15 = BodyVolume(doc)
4907: stepName = "model.Flanges.Add"
4908: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
4909: stepName = "helpers.CheckFeature"
4910: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
4911: stepName = "helpers.BodyVolume"
4912: volume16 = BodyVolume(doc)
4913: stepName = "helpers.MakeHem"
4914: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
4915: stepName = "helpers.CheckFeature"
4916: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
4918: stepName = "helpers.BasePlane"
4919: plane1 = BasePlane(doc, "XY")
4920: stepName = "doc.ProfileSets.Add"
4921: ps2 = doc.ProfileSets.Add()
4922: stepName = "ps2.Profiles.Add"
4923: profile3 = ps2.Profiles.Add(plane1)
4924: stepName = "profile3.Lines2d.AddBy2Points"
4925: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4926: stepName = "profile3.Lines2d.AddBy2Points"
4927: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4928: stepName = "profile3.Lines2d.AddBy2Points"
4929: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4930: stepName = "profile3.Lines2d.AddBy2Points"
4931: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4932: stepName = "profile3.Relations2d.AddKeypoint"
4933: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4934: stepName = "profile3.Relations2d.AddKeypoint"
4935: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4936: stepName = "profile3.Relations2d.AddKeypoint"
4937: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4938: stepName = "profile3.Relations2d.AddKeypoint"
4939: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4940: stepName = "profile3.Relations2d.AddFix"
4941: profile3.Relations2d.AddFix(line4)
4942: stepName = "profile3.Relations2d.AddFix"
4943: profile3.Relations2d.AddFix(line6)
4944: stepName = "profile3.Dimensions.Constraint"
4945: profile3.Dimensions.Constraint = False
4946: stepName = "profile3.Dimensions.AddLength"
4947: dimension8 = profile3.Dimensions.AddLength(line4)
4948: stepName = "profile3.Dimensions.AddLength"
4949: dimension9 = profile3.Dimensions.AddLength(line5)
4950: stepName = "profile3.End"
4951: validation10 = profile3.[End](12)
4952: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4953: stepName = "profile3.Visible"
4954: profile3.Visible = False
4955: stepName = "doc.SetGlobalParameter"
4956: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4957: stepName = "doc.SetGlobalParameter"
4958: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4959: stepName = "doc.SetGlobalParameter"
4960: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4961: stepName = "helpers.BodyVolume"
4962: volume11 = BodyVolume(doc)
4963: stepName = "doc.Models.AddBaseTab"
4964: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4965: stepName = "helpers.CheckFeature"
4966: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4967: stepName = "helpers.BodyVolume"
4968: volume12 = BodyVolume(doc)
4969: stepName = "helpers.MultiFlange"
4970: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4971: stepName = "helpers.CheckFeature"
4972: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
4973: stepName = "helpers.MakeFlatPattern"
4974: MakeFlatPattern(doc, model)
            Case "S06a"
4976: stepName = "helpers.BasePlane"
4977: plane1 = BasePlane(doc, "XY")
4978: stepName = "doc.ProfileSets.Add"
4979: ps2 = doc.ProfileSets.Add()
4980: stepName = "ps2.Profiles.Add"
4981: profile3 = ps2.Profiles.Add(plane1)
4982: stepName = "profile3.Lines2d.AddBy2Points"
4983: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4984: stepName = "profile3.Lines2d.AddBy2Points"
4985: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4986: stepName = "profile3.Lines2d.AddBy2Points"
4987: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4988: stepName = "profile3.Lines2d.AddBy2Points"
4989: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4990: stepName = "profile3.Relations2d.AddKeypoint"
4991: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4992: stepName = "profile3.Relations2d.AddKeypoint"
4993: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4994: stepName = "profile3.Relations2d.AddKeypoint"
4995: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4996: stepName = "profile3.Relations2d.AddKeypoint"
4997: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4998: stepName = "profile3.Relations2d.AddFix"
4999: profile3.Relations2d.AddFix(line4)
5000: stepName = "profile3.Relations2d.AddFix"
5001: profile3.Relations2d.AddFix(line6)
5002: stepName = "profile3.Dimensions.Constraint"
5003: profile3.Dimensions.Constraint = False
5004: stepName = "profile3.Dimensions.AddLength"
5005: dimension8 = profile3.Dimensions.AddLength(line4)
5006: stepName = "profile3.Dimensions.AddLength"
5007: dimension9 = profile3.Dimensions.AddLength(line5)
5008: stepName = "profile3.End"
5009: validation10 = profile3.[End](12)
5010: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5011: stepName = "profile3.Visible"
5012: profile3.Visible = False
5013: stepName = "doc.SetGlobalParameter"
5014: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5015: stepName = "doc.SetGlobalParameter"
5016: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5017: stepName = "doc.SetGlobalParameter"
5018: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5019: stepName = "helpers.BodyVolume"
5020: volume11 = BodyVolume(doc)
5021: stepName = "doc.Models.AddBaseTab"
5022: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5023: stepName = "helpers.CheckFeature"
5024: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5025: stepName = "helpers.EdgeAt"
5026: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5027: stepName = "helpers.FlangeDiagnostic"
5028: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
5029: stepName = "helpers.BodyVolume"
5030: volume15 = BodyVolume(doc)
5031: stepName = "model.Flanges.Add"
5032: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
5033: stepName = "helpers.CheckFeature"
5034: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
5035: stepName = "helpers.FlangeRelief"
5036: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
5038: stepName = "helpers.BasePlane"
5039: plane1 = BasePlane(doc, "XY")
5040: stepName = "doc.ProfileSets.Add"
5041: ps2 = doc.ProfileSets.Add()
5042: stepName = "ps2.Profiles.Add"
5043: profile3 = ps2.Profiles.Add(plane1)
5044: stepName = "profile3.Lines2d.AddBy2Points"
5045: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5046: stepName = "profile3.Lines2d.AddBy2Points"
5047: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5048: stepName = "profile3.Lines2d.AddBy2Points"
5049: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5050: stepName = "profile3.Lines2d.AddBy2Points"
5051: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5052: stepName = "profile3.Relations2d.AddKeypoint"
5053: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5054: stepName = "profile3.Relations2d.AddKeypoint"
5055: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5056: stepName = "profile3.Relations2d.AddKeypoint"
5057: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5058: stepName = "profile3.Relations2d.AddKeypoint"
5059: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5060: stepName = "profile3.Relations2d.AddFix"
5061: profile3.Relations2d.AddFix(line4)
5062: stepName = "profile3.Relations2d.AddFix"
5063: profile3.Relations2d.AddFix(line6)
5064: stepName = "profile3.Dimensions.Constraint"
5065: profile3.Dimensions.Constraint = False
5066: stepName = "profile3.Dimensions.AddLength"
5067: dimension8 = profile3.Dimensions.AddLength(line4)
5068: stepName = "profile3.Dimensions.AddLength"
5069: dimension9 = profile3.Dimensions.AddLength(line5)
5070: stepName = "profile3.End"
5071: validation10 = profile3.[End](12)
5072: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5073: stepName = "profile3.Visible"
5074: profile3.Visible = False
5075: stepName = "doc.SetGlobalParameter"
5076: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5077: stepName = "doc.SetGlobalParameter"
5078: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5079: stepName = "doc.SetGlobalParameter"
5080: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5081: stepName = "helpers.BodyVolume"
5082: volume11 = BodyVolume(doc)
5083: stepName = "doc.Models.AddBaseTab"
5084: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5085: stepName = "helpers.CheckFeature"
5086: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5087: stepName = "helpers.EdgeAt"
5088: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5089: stepName = "helpers.FlangeDiagnostic"
5090: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
5091: stepName = "helpers.BodyVolume"
5092: volume15 = BodyVolume(doc)
5093: stepName = "model.Flanges.Add"
5094: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
5095: stepName = "helpers.CheckFeature"
5096: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
5097: stepName = "helpers.FlangeRelief"
5098: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
5100: stepName = "helpers.BasePlane"
5101: plane1 = BasePlane(doc, "XY")
5102: stepName = "doc.ProfileSets.Add"
5103: ps2 = doc.ProfileSets.Add()
5104: stepName = "ps2.Profiles.Add"
5105: profile3 = ps2.Profiles.Add(plane1)
5106: stepName = "profile3.Lines2d.AddBy2Points"
5107: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5108: stepName = "profile3.Lines2d.AddBy2Points"
5109: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5110: stepName = "profile3.Lines2d.AddBy2Points"
5111: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5112: stepName = "profile3.Lines2d.AddBy2Points"
5113: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5114: stepName = "profile3.Relations2d.AddKeypoint"
5115: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5116: stepName = "profile3.Relations2d.AddKeypoint"
5117: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5118: stepName = "profile3.Relations2d.AddKeypoint"
5119: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5120: stepName = "profile3.Relations2d.AddKeypoint"
5121: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5122: stepName = "profile3.Relations2d.AddFix"
5123: profile3.Relations2d.AddFix(line4)
5124: stepName = "profile3.Relations2d.AddFix"
5125: profile3.Relations2d.AddFix(line6)
5126: stepName = "profile3.Dimensions.Constraint"
5127: profile3.Dimensions.Constraint = False
5128: stepName = "profile3.Dimensions.AddLength"
5129: dimension8 = profile3.Dimensions.AddLength(line4)
5130: stepName = "profile3.Dimensions.AddLength"
5131: dimension9 = profile3.Dimensions.AddLength(line5)
5132: stepName = "profile3.End"
5133: validation10 = profile3.[End](12)
5134: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5135: stepName = "profile3.Visible"
5136: profile3.Visible = False
5137: stepName = "doc.SetGlobalParameter"
5138: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5139: stepName = "doc.SetGlobalParameter"
5140: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5141: stepName = "doc.SetGlobalParameter"
5142: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5143: stepName = "helpers.BodyVolume"
5144: volume11 = BodyVolume(doc)
5145: stepName = "doc.Models.AddBaseTab"
5146: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5147: stepName = "helpers.CheckFeature"
5148: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5149: stepName = "helpers.EdgeAt"
5150: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5151: stepName = "helpers.FlangeDiagnostic"
5152: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
5153: stepName = "helpers.BodyVolume"
5154: volume15 = BodyVolume(doc)
5155: stepName = "model.Flanges.Add"
5156: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
5157: stepName = "helpers.CheckFeature"
5158: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
5159: stepName = "helpers.FlangeRelief"
5160: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
5162: stepName = "helpers.BasePlane"
5163: plane1 = BasePlane(doc, "XY")
5164: stepName = "doc.ProfileSets.Add"
5165: ps2 = doc.ProfileSets.Add()
5166: stepName = "ps2.Profiles.Add"
5167: profile3 = ps2.Profiles.Add(plane1)
5168: stepName = "profile3.Lines2d.AddBy2Points"
5169: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5170: stepName = "profile3.Lines2d.AddBy2Points"
5171: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5172: stepName = "profile3.Lines2d.AddBy2Points"
5173: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5174: stepName = "profile3.Lines2d.AddBy2Points"
5175: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5176: stepName = "profile3.Relations2d.AddKeypoint"
5177: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5178: stepName = "profile3.Relations2d.AddKeypoint"
5179: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5180: stepName = "profile3.Relations2d.AddKeypoint"
5181: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5182: stepName = "profile3.Relations2d.AddKeypoint"
5183: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5184: stepName = "profile3.Relations2d.AddFix"
5185: profile3.Relations2d.AddFix(line4)
5186: stepName = "profile3.Relations2d.AddFix"
5187: profile3.Relations2d.AddFix(line6)
5188: stepName = "profile3.Dimensions.Constraint"
5189: profile3.Dimensions.Constraint = False
5190: stepName = "profile3.Dimensions.AddLength"
5191: dimension8 = profile3.Dimensions.AddLength(line4)
5192: stepName = "profile3.Dimensions.AddLength"
5193: dimension9 = profile3.Dimensions.AddLength(line5)
5194: stepName = "profile3.End"
5195: validation10 = profile3.[End](12)
5196: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5197: stepName = "profile3.Visible"
5198: profile3.Visible = False
5199: stepName = "doc.SetGlobalParameter"
5200: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5201: stepName = "doc.SetGlobalParameter"
5202: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5203: stepName = "doc.SetGlobalParameter"
5204: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5205: stepName = "helpers.BodyVolume"
5206: volume11 = BodyVolume(doc)
5207: stepName = "doc.Models.AddBaseTab"
5208: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5209: stepName = "helpers.CheckFeature"
5210: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5211: stepName = "helpers.EdgeAt"
5212: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5213: stepName = "helpers.FlangeDiagnostic"
5214: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, 0.001, 0.44, 1.5707963267948966)
5215: stepName = "helpers.BodyVolume"
5216: volume15 = BodyVolume(doc)
5217: stepName = "model.Flanges.Add"
5218: flange14 = InvokeFlange(model.Flanges, New Object() {edge12, ApiConstant("FeaturePropertyConstants", "igLeft"), 0.02, System.Reflection.Missing.Value, 0.001, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 0.44, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), ApiConstant("FeaturePropertyConstants", "igNone"), 0.0})
5219: stepName = "helpers.CheckFeature"
5220: CheckFeature(doc, flange14, volume15, "add", "model.Flanges.Add", False)
5221: stepName = "helpers.FlangeRelief"
5222: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
5224: stepName = "helpers.BasePlane"
5225: plane1 = BasePlane(doc, "XY")
5226: stepName = "doc.ProfileSets.Add"
5227: ps2 = doc.ProfileSets.Add()
5228: stepName = "ps2.Profiles.Add"
5229: profile3 = ps2.Profiles.Add(plane1)
5230: stepName = "profile3.Lines2d.AddBy2Points"
5231: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5232: stepName = "profile3.Lines2d.AddBy2Points"
5233: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5234: stepName = "profile3.Lines2d.AddBy2Points"
5235: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5236: stepName = "profile3.Lines2d.AddBy2Points"
5237: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5238: stepName = "profile3.Relations2d.AddKeypoint"
5239: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5240: stepName = "profile3.Relations2d.AddKeypoint"
5241: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5242: stepName = "profile3.Relations2d.AddKeypoint"
5243: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5244: stepName = "profile3.Relations2d.AddKeypoint"
5245: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5246: stepName = "profile3.Relations2d.AddFix"
5247: profile3.Relations2d.AddFix(line4)
5248: stepName = "profile3.Relations2d.AddFix"
5249: profile3.Relations2d.AddFix(line6)
5250: stepName = "profile3.Dimensions.Constraint"
5251: profile3.Dimensions.Constraint = False
5252: stepName = "profile3.Dimensions.AddLength"
5253: dimension8 = profile3.Dimensions.AddLength(line4)
5254: stepName = "profile3.Dimensions.AddLength"
5255: dimension9 = profile3.Dimensions.AddLength(line5)
5256: stepName = "profile3.End"
5257: validation10 = profile3.[End](12)
5258: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5259: stepName = "profile3.Visible"
5260: profile3.Visible = False
5261: stepName = "doc.SetGlobalParameter"
5262: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5263: stepName = "doc.SetGlobalParameter"
5264: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5265: stepName = "doc.SetGlobalParameter"
5266: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5267: stepName = "helpers.BodyVolume"
5268: volume11 = BodyVolume(doc)
5269: stepName = "doc.Models.AddBaseTab"
5270: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5271: stepName = "helpers.CheckFeature"
5272: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5273: stepName = "helpers.EdgeAt"
5274: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5275: stepName = "helpers.BodyVolume"
5276: volume14 = BodyVolume(doc)
5277: stepName = "model.Rounds.Add"
5278: array81 = TypedArray("Edge", New Object() {edge12})
5279: array82 = TypedArray("Double", New Object() {0.003})
5280: round13 = model.Rounds.Add(1, array81, array82)
5281: stepName = "helpers.CheckFeature"
5282: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
5284: stepName = "helpers.BasePlane"
5285: plane1 = BasePlane(doc, "XY")
5286: stepName = "doc.ProfileSets.Add"
5287: ps2 = doc.ProfileSets.Add()
5288: stepName = "ps2.Profiles.Add"
5289: profile3 = ps2.Profiles.Add(plane1)
5290: stepName = "profile3.Lines2d.AddBy2Points"
5291: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5292: stepName = "profile3.Lines2d.AddBy2Points"
5293: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5294: stepName = "profile3.Lines2d.AddBy2Points"
5295: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5296: stepName = "profile3.Lines2d.AddBy2Points"
5297: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5298: stepName = "profile3.Relations2d.AddKeypoint"
5299: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5300: stepName = "profile3.Relations2d.AddKeypoint"
5301: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5302: stepName = "profile3.Relations2d.AddKeypoint"
5303: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5304: stepName = "profile3.Relations2d.AddKeypoint"
5305: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5306: stepName = "profile3.Relations2d.AddFix"
5307: profile3.Relations2d.AddFix(line4)
5308: stepName = "profile3.Relations2d.AddFix"
5309: profile3.Relations2d.AddFix(line6)
5310: stepName = "profile3.Dimensions.Constraint"
5311: profile3.Dimensions.Constraint = False
5312: stepName = "profile3.Dimensions.AddLength"
5313: dimension8 = profile3.Dimensions.AddLength(line4)
5314: stepName = "profile3.Dimensions.AddLength"
5315: dimension9 = profile3.Dimensions.AddLength(line5)
5316: stepName = "profile3.End"
5317: validation10 = profile3.[End](12)
5318: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5319: stepName = "profile3.Visible"
5320: profile3.Visible = False
5321: stepName = "doc.SetGlobalParameter"
5322: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5323: stepName = "doc.SetGlobalParameter"
5324: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5325: stepName = "doc.SetGlobalParameter"
5326: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5327: stepName = "helpers.BodyVolume"
5328: volume11 = BodyVolume(doc)
5329: stepName = "doc.Models.AddBaseTab"
5330: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5331: stepName = "helpers.CheckFeature"
5332: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5333: stepName = "helpers.EdgeAt"
5334: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5335: stepName = "helpers.BodyVolume"
5336: volume14 = BodyVolume(doc)
5337: stepName = "model.Rounds.Add"
5338: array83 = TypedArray("Edge", New Object() {edge12})
5339: array84 = TypedArray("Double", New Object() {0.005})
5340: round13 = model.Rounds.Add(1, array83, array84)
5341: stepName = "helpers.CheckFeature"
5342: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
5344: stepName = "helpers.BasePlane"
5345: plane1 = BasePlane(doc, "XY")
5346: stepName = "doc.ProfileSets.Add"
5347: ps2 = doc.ProfileSets.Add()
5348: stepName = "ps2.Profiles.Add"
5349: profile3 = ps2.Profiles.Add(plane1)
5350: stepName = "profile3.Lines2d.AddBy2Points"
5351: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5352: stepName = "profile3.Lines2d.AddBy2Points"
5353: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5354: stepName = "profile3.Lines2d.AddBy2Points"
5355: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5356: stepName = "profile3.Lines2d.AddBy2Points"
5357: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5358: stepName = "profile3.Relations2d.AddKeypoint"
5359: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5360: stepName = "profile3.Relations2d.AddKeypoint"
5361: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5362: stepName = "profile3.Relations2d.AddKeypoint"
5363: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5364: stepName = "profile3.Relations2d.AddKeypoint"
5365: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5366: stepName = "profile3.Relations2d.AddFix"
5367: profile3.Relations2d.AddFix(line4)
5368: stepName = "profile3.Relations2d.AddFix"
5369: profile3.Relations2d.AddFix(line6)
5370: stepName = "profile3.Dimensions.Constraint"
5371: profile3.Dimensions.Constraint = False
5372: stepName = "profile3.Dimensions.AddLength"
5373: dimension8 = profile3.Dimensions.AddLength(line4)
5374: stepName = "profile3.Dimensions.AddLength"
5375: dimension9 = profile3.Dimensions.AddLength(line5)
5376: stepName = "profile3.End"
5377: validation10 = profile3.[End](12)
5378: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5379: stepName = "profile3.Visible"
5380: profile3.Visible = False
5381: stepName = "doc.SetGlobalParameter"
5382: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5383: stepName = "doc.SetGlobalParameter"
5384: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5385: stepName = "doc.SetGlobalParameter"
5386: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5387: stepName = "helpers.BodyVolume"
5388: volume11 = BodyVolume(doc)
5389: stepName = "doc.Models.AddBaseTab"
5390: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5391: stepName = "helpers.CheckFeature"
5392: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5393: stepName = "helpers.EdgeAt"
5394: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
5395: stepName = "helpers.EdgeAt"
5396: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
5397: stepName = "helpers.EdgeAt"
5398: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5399: stepName = "helpers.EdgeAt"
5400: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
5401: stepName = "helpers.BodyVolume"
5402: volume17 = BodyVolume(doc)
5403: stepName = "model.Rounds.Add"
5404: array85 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
5405: array86 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
5406: round16 = model.Rounds.Add(4, array85, array86)
5407: stepName = "helpers.CheckFeature"
5408: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
5410: stepName = "helpers.BasePlane"
5411: plane1 = BasePlane(doc, "XY")
5412: stepName = "doc.ProfileSets.Add"
5413: ps2 = doc.ProfileSets.Add()
5414: stepName = "ps2.Profiles.Add"
5415: profile3 = ps2.Profiles.Add(plane1)
5416: stepName = "profile3.Lines2d.AddBy2Points"
5417: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5418: stepName = "profile3.Lines2d.AddBy2Points"
5419: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5420: stepName = "profile3.Lines2d.AddBy2Points"
5421: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5422: stepName = "profile3.Lines2d.AddBy2Points"
5423: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5424: stepName = "profile3.Relations2d.AddKeypoint"
5425: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5426: stepName = "profile3.Relations2d.AddKeypoint"
5427: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5428: stepName = "profile3.Relations2d.AddKeypoint"
5429: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5430: stepName = "profile3.Relations2d.AddKeypoint"
5431: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5432: stepName = "profile3.Relations2d.AddFix"
5433: profile3.Relations2d.AddFix(line4)
5434: stepName = "profile3.Relations2d.AddFix"
5435: profile3.Relations2d.AddFix(line6)
5436: stepName = "profile3.Dimensions.Constraint"
5437: profile3.Dimensions.Constraint = False
5438: stepName = "profile3.Dimensions.AddLength"
5439: dimension8 = profile3.Dimensions.AddLength(line4)
5440: stepName = "profile3.Dimensions.AddLength"
5441: dimension9 = profile3.Dimensions.AddLength(line5)
5442: stepName = "profile3.End"
5443: validation10 = profile3.[End](12)
5444: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5445: stepName = "profile3.Visible"
5446: profile3.Visible = False
5447: stepName = "doc.SetGlobalParameter"
5448: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5449: stepName = "doc.SetGlobalParameter"
5450: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5451: stepName = "doc.SetGlobalParameter"
5452: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5453: stepName = "helpers.BodyVolume"
5454: volume11 = BodyVolume(doc)
5455: stepName = "doc.Models.AddBaseTab"
5456: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5457: stepName = "helpers.CheckFeature"
5458: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5459: stepName = "helpers.FaceAt"
5460: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5461: stepName = "doc.RefPlanes.AddParallelByDistance"
5462: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5463: stepName = "doc.ProfileSets.Add"
5464: ps14 = doc.ProfileSets.Add()
5465: stepName = "ps14.Profiles.Add"
5466: profile15 = ps14.Profiles.Add(plane13)
5467: stepName = "profile15.Holes2d.Add"
5468: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5469: stepName = "profile15.End"
5470: validation17 = profile15.[End](1)
5471: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5472: stepName = "profile15.Visible"
5473: profile15.Visible = False
5474: stepName = "doc.HoleDataCollection.Add"
5475: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5476: stepName = "helpers.BodyVolume"
5477: volume20 = BodyVolume(doc)
5478: stepName = "model.Holes.AddThroughAll"
5479: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5480: stepName = "helpers.CheckFeature"
5481: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
5483: stepName = "helpers.BasePlane"
5484: plane1 = BasePlane(doc, "XY")
5485: stepName = "doc.ProfileSets.Add"
5486: ps2 = doc.ProfileSets.Add()
5487: stepName = "ps2.Profiles.Add"
5488: profile3 = ps2.Profiles.Add(plane1)
5489: stepName = "profile3.Lines2d.AddBy2Points"
5490: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5491: stepName = "profile3.Lines2d.AddBy2Points"
5492: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5493: stepName = "profile3.Lines2d.AddBy2Points"
5494: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5495: stepName = "profile3.Lines2d.AddBy2Points"
5496: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5497: stepName = "profile3.Relations2d.AddKeypoint"
5498: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5499: stepName = "profile3.Relations2d.AddKeypoint"
5500: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5501: stepName = "profile3.Relations2d.AddKeypoint"
5502: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5503: stepName = "profile3.Relations2d.AddKeypoint"
5504: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5505: stepName = "profile3.Relations2d.AddFix"
5506: profile3.Relations2d.AddFix(line4)
5507: stepName = "profile3.Relations2d.AddFix"
5508: profile3.Relations2d.AddFix(line6)
5509: stepName = "profile3.Dimensions.Constraint"
5510: profile3.Dimensions.Constraint = False
5511: stepName = "profile3.Dimensions.AddLength"
5512: dimension8 = profile3.Dimensions.AddLength(line4)
5513: stepName = "profile3.Dimensions.AddLength"
5514: dimension9 = profile3.Dimensions.AddLength(line5)
5515: stepName = "profile3.End"
5516: validation10 = profile3.[End](12)
5517: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5518: stepName = "profile3.Visible"
5519: profile3.Visible = False
5520: stepName = "doc.SetGlobalParameter"
5521: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5522: stepName = "doc.SetGlobalParameter"
5523: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5524: stepName = "doc.SetGlobalParameter"
5525: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5526: stepName = "helpers.BodyVolume"
5527: volume11 = BodyVolume(doc)
5528: stepName = "doc.Models.AddBaseTab"
5529: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5530: stepName = "helpers.CheckFeature"
5531: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5532: stepName = "helpers.FaceAt"
5533: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5534: stepName = "doc.RefPlanes.AddParallelByDistance"
5535: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5536: stepName = "doc.ProfileSets.Add"
5537: ps14 = doc.ProfileSets.Add()
5538: stepName = "ps14.Profiles.Add"
5539: profile15 = ps14.Profiles.Add(plane13)
5540: stepName = "profile15.Holes2d.Add"
5541: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5542: stepName = "profile15.End"
5543: validation17 = profile15.[End](1)
5544: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5545: stepName = "profile15.Visible"
5546: profile15.Visible = False
5547: stepName = "doc.HoleDataCollection.Add"
5548: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5549: stepName = "helpers.BodyVolume"
5550: volume20 = BodyVolume(doc)
5551: stepName = "model.Holes.AddThroughAll"
5552: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5553: stepName = "helpers.CheckFeature"
5554: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5555: stepName = "helpers.BasePlane"
5556: plane21 = BasePlane(doc, "XY")
5557: stepName = "helpers.BodyVolume"
5558: volume23 = BodyVolume(doc)
5559: stepName = "model.Patterns.AddByRectangular"
5560: array87 = TypedArray("Hole", New Object() {hole19})
5561: pattern22 = model.Patterns.AddByRectangular(1, array87, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5562: stepName = "helpers.CheckFeature"
5563: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
5565: stepName = "helpers.BasePlane"
5566: plane1 = BasePlane(doc, "XY")
5567: stepName = "doc.ProfileSets.Add"
5568: ps2 = doc.ProfileSets.Add()
5569: stepName = "ps2.Profiles.Add"
5570: profile3 = ps2.Profiles.Add(plane1)
5571: stepName = "profile3.Lines2d.AddBy2Points"
5572: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5573: stepName = "profile3.Lines2d.AddBy2Points"
5574: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5575: stepName = "profile3.Lines2d.AddBy2Points"
5576: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5577: stepName = "profile3.Lines2d.AddBy2Points"
5578: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5579: stepName = "profile3.Relations2d.AddKeypoint"
5580: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5581: stepName = "profile3.Relations2d.AddKeypoint"
5582: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5583: stepName = "profile3.Relations2d.AddKeypoint"
5584: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5585: stepName = "profile3.Relations2d.AddKeypoint"
5586: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5587: stepName = "profile3.Relations2d.AddFix"
5588: profile3.Relations2d.AddFix(line4)
5589: stepName = "profile3.Relations2d.AddFix"
5590: profile3.Relations2d.AddFix(line6)
5591: stepName = "profile3.Dimensions.Constraint"
5592: profile3.Dimensions.Constraint = False
5593: stepName = "profile3.Dimensions.AddLength"
5594: dimension8 = profile3.Dimensions.AddLength(line4)
5595: stepName = "profile3.Dimensions.AddLength"
5596: dimension9 = profile3.Dimensions.AddLength(line5)
5597: stepName = "profile3.End"
5598: validation10 = profile3.[End](12)
5599: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5600: stepName = "profile3.Visible"
5601: profile3.Visible = False
5602: stepName = "doc.SetGlobalParameter"
5603: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5604: stepName = "doc.SetGlobalParameter"
5605: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5606: stepName = "doc.SetGlobalParameter"
5607: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5608: stepName = "helpers.BodyVolume"
5609: volume11 = BodyVolume(doc)
5610: stepName = "doc.Models.AddBaseTab"
5611: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5612: stepName = "helpers.CheckFeature"
5613: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5614: stepName = "helpers.FaceAt"
5615: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5616: stepName = "doc.RefPlanes.AddParallelByDistance"
5617: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5618: stepName = "doc.ProfileSets.Add"
5619: ps14 = doc.ProfileSets.Add()
5620: stepName = "ps14.Profiles.Add"
5621: profile15 = ps14.Profiles.Add(plane13)
5622: stepName = "profile15.Holes2d.Add"
5623: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5624: stepName = "profile15.End"
5625: validation17 = profile15.[End](1)
5626: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5627: stepName = "profile15.Visible"
5628: profile15.Visible = False
5629: stepName = "doc.HoleDataCollection.Add"
5630: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5631: stepName = "helpers.BodyVolume"
5632: volume20 = BodyVolume(doc)
5633: stepName = "model.Holes.AddThroughAll"
5634: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5635: stepName = "helpers.CheckFeature"
5636: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5637: stepName = "helpers.BasePlane"
5638: plane21 = BasePlane(doc, "XY")
5639: stepName = "helpers.BodyVolume"
5640: volume23 = BodyVolume(doc)
5641: stepName = "model.Patterns.AddByRectangular"
5642: array88 = TypedArray("Hole", New Object() {hole19})
5643: pattern22 = model.Patterns.AddByRectangular(1, array88, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5644: stepName = "helpers.CheckFeature"
5645: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5646: stepName = "helpers.BasePlane"
5647: plane24 = BasePlane(doc, "YZ")
5648: stepName = "doc.RefPlanes.AddParallelByDistance"
5649: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5650: stepName = "helpers.BasePlane"
5651: plane26 = BasePlane(doc, "YZ")
5652: stepName = "doc.RefPlanes.AddParallelByDistance"
5653: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5654: stepName = "helpers.BodyVolume"
5655: volume29 = BodyVolume(doc)
5656: stepName = "model.MirrorCopies.Add"
5657: array89 = TypedArray("Object", New Object() {hole19, pattern22})
5658: mirror28 = model.MirrorCopies.Add(plane27, 2, array89)
5659: stepName = "helpers.CheckFeature"
5660: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
5662: stepName = "helpers.BasePlane"
5663: plane1 = BasePlane(doc, "XY")
5664: stepName = "doc.ProfileSets.Add"
5665: ps2 = doc.ProfileSets.Add()
5666: stepName = "ps2.Profiles.Add"
5667: profile3 = ps2.Profiles.Add(plane1)
5668: stepName = "profile3.Lines2d.AddBy2Points"
5669: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5670: stepName = "profile3.Lines2d.AddBy2Points"
5671: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5672: stepName = "profile3.Lines2d.AddBy2Points"
5673: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5674: stepName = "profile3.Lines2d.AddBy2Points"
5675: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5676: stepName = "profile3.Relations2d.AddKeypoint"
5677: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5678: stepName = "profile3.Relations2d.AddKeypoint"
5679: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5680: stepName = "profile3.Relations2d.AddKeypoint"
5681: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5682: stepName = "profile3.Relations2d.AddKeypoint"
5683: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5684: stepName = "profile3.Relations2d.AddFix"
5685: profile3.Relations2d.AddFix(line4)
5686: stepName = "profile3.Relations2d.AddFix"
5687: profile3.Relations2d.AddFix(line6)
5688: stepName = "profile3.Dimensions.Constraint"
5689: profile3.Dimensions.Constraint = False
5690: stepName = "profile3.Dimensions.AddLength"
5691: dimension8 = profile3.Dimensions.AddLength(line4)
5692: stepName = "profile3.Dimensions.AddLength"
5693: dimension9 = profile3.Dimensions.AddLength(line5)
5694: stepName = "profile3.End"
5695: validation10 = profile3.[End](12)
5696: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5697: stepName = "profile3.Visible"
5698: profile3.Visible = False
5699: stepName = "doc.SetGlobalParameter"
5700: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5701: stepName = "doc.SetGlobalParameter"
5702: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5703: stepName = "doc.SetGlobalParameter"
5704: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5705: stepName = "helpers.BodyVolume"
5706: volume11 = BodyVolume(doc)
5707: stepName = "doc.Models.AddBaseTab"
5708: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5709: stepName = "helpers.CheckFeature"
5710: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5711: stepName = "helpers.FaceAt"
5712: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5713: stepName = "doc.RefPlanes.AddParallelByDistance"
5714: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5715: stepName = "doc.ProfileSets.Add"
5716: ps14 = doc.ProfileSets.Add()
5717: stepName = "ps14.Profiles.Add"
5718: profile15 = ps14.Profiles.Add(plane13)
5719: stepName = "profile15.Holes2d.Add"
5720: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5721: stepName = "profile15.End"
5722: validation17 = profile15.[End](1)
5723: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5724: stepName = "profile15.Visible"
5725: profile15.Visible = False
5726: stepName = "doc.HoleDataCollection.Add"
5727: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5728: stepName = "helpers.BodyVolume"
5729: volume20 = BodyVolume(doc)
5730: stepName = "model.Holes.AddThroughAll"
5731: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5732: stepName = "helpers.CheckFeature"
5733: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5734: stepName = "helpers.BasePlane"
5735: plane21 = BasePlane(doc, "XY")
5736: stepName = "helpers.BodyVolume"
5737: volume23 = BodyVolume(doc)
5738: stepName = "model.Patterns.AddByRectangular"
5739: array90 = TypedArray("Hole", New Object() {hole19})
5740: pattern22 = model.Patterns.AddByRectangular(1, array90, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5741: stepName = "helpers.CheckFeature"
5742: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5743: stepName = "helpers.BasePlane"
5744: plane24 = BasePlane(doc, "YZ")
5745: stepName = "doc.RefPlanes.AddParallelByDistance"
5746: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5747: stepName = "helpers.BasePlane"
5748: plane26 = BasePlane(doc, "YZ")
5749: stepName = "doc.RefPlanes.AddParallelByDistance"
5750: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5751: stepName = "helpers.BodyVolume"
5752: volume29 = BodyVolume(doc)
5753: stepName = "model.MirrorCopies.Add"
5754: array91 = TypedArray("Object", New Object() {hole19, pattern22})
5755: mirror28 = model.MirrorCopies.Add(plane27, 2, array91)
5756: stepName = "helpers.CheckFeature"
5757: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
5758: stepName = "helpers.MakeFlatPattern"
5759: MakeFlatPattern(doc, model)
            Case "A01a"
5761: stepName = "helpers.Dependency"
5762: filename1 = Dependency("P01a")
5763: stepName = "doc.Occurrences.AddByFilename"
5764: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5765: stepName = "helpers.ClearInitialRelations"
5766: ClearInitialRelations(occurrence2)
5767: stepName = "occurrence2.PutTransform"
5768: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5769: stepName = "doc.Relations3d.AddGround"
5770: ground3 = doc.Relations3d.AddGround(occurrence2)
5771: stepName = "helpers.Dependency"
5772: filename4 = Dependency("P02a")
5773: stepName = "doc.Occurrences.AddByFilename"
5774: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5775: stepName = "helpers.ClearInitialRelations"
5776: ClearInitialRelations(occurrence5)
5777: stepName = "occurrence5.PutTransform"
5778: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5779: stepName = "helpers.CheckAssembly"
5780: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
5782: stepName = "helpers.Dependency"
5783: filename1 = Dependency("P01a")
5784: stepName = "doc.Occurrences.AddByFilename"
5785: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5786: stepName = "helpers.ClearInitialRelations"
5787: ClearInitialRelations(occurrence2)
5788: stepName = "occurrence2.PutTransform"
5789: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5790: stepName = "doc.Relations3d.AddGround"
5791: ground3 = doc.Relations3d.AddGround(occurrence2)
5792: stepName = "helpers.Dependency"
5793: filename4 = Dependency("P02a")
5794: stepName = "doc.Occurrences.AddByFilename"
5795: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5796: stepName = "helpers.ClearInitialRelations"
5797: ClearInitialRelations(occurrence5)
5798: stepName = "occurrence5.PutTransform"
5799: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5800: stepName = "ground3.Delete"
5801: ground3.Delete()
5802: stepName = "helpers.CheckAssembly"
5803: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
5805: stepName = "helpers.Dependency"
5806: filename1 = Dependency("P01a")
5807: stepName = "doc.Occurrences.AddByFilename"
5808: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5809: stepName = "helpers.ClearInitialRelations"
5810: ClearInitialRelations(occurrence2)
5811: stepName = "occurrence2.PutTransform"
5812: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5813: stepName = "doc.Relations3d.AddGround"
5814: ground3 = doc.Relations3d.AddGround(occurrence2)
5815: stepName = "helpers.Dependency"
5816: filename4 = Dependency("P02a")
5817: stepName = "doc.Occurrences.AddByFilename"
5818: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5819: stepName = "helpers.ClearInitialRelations"
5820: ClearInitialRelations(occurrence5)
5821: stepName = "occurrence5.PutTransform"
5822: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5823: stepName = "doc.Relations3d.AddGround"
5824: ground6 = doc.Relations3d.AddGround(occurrence5)
5825: stepName = "helpers.CheckAssembly"
5826: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
5828: stepName = "helpers.Dependency"
5829: filename1 = Dependency("P01a")
5830: stepName = "doc.Occurrences.AddByFilename"
5831: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5832: stepName = "helpers.ClearInitialRelations"
5833: ClearInitialRelations(occurrence2)
5834: stepName = "occurrence2.PutTransform"
5835: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5836: stepName = "doc.Relations3d.AddGround"
5837: ground3 = doc.Relations3d.AddGround(occurrence2)
5838: stepName = "helpers.Dependency"
5839: filename4 = Dependency("P02a")
5840: stepName = "doc.Occurrences.AddByFilename"
5841: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5842: stepName = "helpers.ClearInitialRelations"
5843: ClearInitialRelations(occurrence5)
5844: stepName = "occurrence5.PutTransform"
5845: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5846: stepName = "occurrence5.Visible"
5847: occurrence5.Visible = False
5848: stepName = "helpers.CheckAssembly"
5849: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
5851: stepName = "helpers.Dependency"
5852: filename1 = Dependency("P01a")
5853: stepName = "doc.Occurrences.AddByFilename"
5854: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5855: stepName = "helpers.ClearInitialRelations"
5856: ClearInitialRelations(occurrence2)
5857: stepName = "occurrence2.PutTransform"
5858: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5859: stepName = "doc.Relations3d.AddGround"
5860: ground3 = doc.Relations3d.AddGround(occurrence2)
5861: stepName = "helpers.Dependency"
5862: filename4 = Dependency("P02a")
5863: stepName = "doc.Occurrences.AddByFilename"
5864: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5865: stepName = "helpers.ClearInitialRelations"
5866: ClearInitialRelations(occurrence5)
5867: stepName = "occurrence5.PutTransform"
5868: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5869: stepName = "helpers.SuppressOccurrence"
5870: SuppressOccurrence(occurrence5, True)
5871: stepName = "helpers.CheckAssembly"
5872: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
5874: stepName = "helpers.Dependency"
5875: filename1 = Dependency("P01a")
5876: stepName = "doc.Occurrences.AddByFilename"
5877: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5878: stepName = "helpers.ClearInitialRelations"
5879: ClearInitialRelations(occurrence2)
5880: stepName = "occurrence2.PutTransform"
5881: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5882: stepName = "doc.Relations3d.AddGround"
5883: ground3 = doc.Relations3d.AddGround(occurrence2)
5884: stepName = "helpers.Dependency"
5885: filename4 = Dependency("P02a")
5886: stepName = "doc.Occurrences.AddByFilename"
5887: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5888: stepName = "helpers.ClearInitialRelations"
5889: ClearInitialRelations(occurrence5)
5890: stepName = "occurrence5.PutTransform"
5891: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5892: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5893: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5894: stepName = "helpers.FaceAt"
5895: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5896: stepName = "doc.CreateReference"
5897: reference8 = doc.CreateReference(occurrence5, face7)
5898: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5899: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5900: stepName = "helpers.FaceAt"
5901: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
5902: stepName = "doc.CreateReference"
5903: reference11 = doc.CreateReference(occurrence2, face10)
5904: stepName = "doc.Relations3d.AddPlanar"
5905: array92 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5906: array93 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
5907: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array92, array93)
5908: stepName = "relation12.FixedOffset"
5909: relation12.FixedOffset = True
5910: stepName = "relation12.Offset"
5911: relation12.Offset = 0.0
5912: stepName = "relation12.NormalsAligned"
5913: relation12.NormalsAligned = False
5914: stepName = "helpers.CheckJoint"
5915: CheckJoint(relation12, "planar", 0.0, 0.0, False)
5916: stepName = "helpers.CheckAssembly"
5917: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
5919: stepName = "helpers.Dependency"
5920: filename1 = Dependency("P01a")
5921: stepName = "doc.Occurrences.AddByFilename"
5922: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5923: stepName = "helpers.ClearInitialRelations"
5924: ClearInitialRelations(occurrence2)
5925: stepName = "occurrence2.PutTransform"
5926: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5927: stepName = "doc.Relations3d.AddGround"
5928: ground3 = doc.Relations3d.AddGround(occurrence2)
5929: stepName = "helpers.Dependency"
5930: filename4 = Dependency("P02a")
5931: stepName = "doc.Occurrences.AddByFilename"
5932: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5933: stepName = "helpers.ClearInitialRelations"
5934: ClearInitialRelations(occurrence5)
5935: stepName = "occurrence5.PutTransform"
5936: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5937: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5938: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5939: stepName = "helpers.FaceAt"
5940: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5941: stepName = "doc.CreateReference"
5942: reference8 = doc.CreateReference(occurrence5, face7)
5943: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5944: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5945: stepName = "helpers.FaceAt"
5946: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
5947: stepName = "doc.CreateReference"
5948: reference11 = doc.CreateReference(occurrence2, face10)
5949: stepName = "doc.Relations3d.AddPlanar"
5950: array94 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5951: array95 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
5952: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array94, array95)
5953: stepName = "relation12.FixedOffset"
5954: relation12.FixedOffset = True
5955: stepName = "relation12.Offset"
5956: relation12.Offset = 0.005
5957: stepName = "relation12.NormalsAligned"
5958: relation12.NormalsAligned = False
5959: stepName = "helpers.CheckJoint"
5960: CheckJoint(relation12, "planar", 0.005, 0.0, False)
5961: stepName = "helpers.CheckAssembly"
5962: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
5964: stepName = "helpers.Dependency"
5965: filename1 = Dependency("P01a")
5966: stepName = "doc.Occurrences.AddByFilename"
5967: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5968: stepName = "helpers.ClearInitialRelations"
5969: ClearInitialRelations(occurrence2)
5970: stepName = "occurrence2.PutTransform"
5971: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5972: stepName = "doc.Relations3d.AddGround"
5973: ground3 = doc.Relations3d.AddGround(occurrence2)
5974: stepName = "helpers.Dependency"
5975: filename4 = Dependency("P02a")
5976: stepName = "doc.Occurrences.AddByFilename"
5977: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5978: stepName = "helpers.ClearInitialRelations"
5979: ClearInitialRelations(occurrence5)
5980: stepName = "occurrence5.PutTransform"
5981: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5982: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5983: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5984: stepName = "helpers.FaceAt"
5985: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5986: stepName = "doc.CreateReference"
5987: reference8 = doc.CreateReference(occurrence5, face7)
5988: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5989: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5990: stepName = "helpers.FaceAt"
5991: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
5992: stepName = "doc.CreateReference"
5993: reference11 = doc.CreateReference(occurrence2, face10)
5994: stepName = "doc.Relations3d.AddPlanar"
5995: array96 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5996: array97 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
5997: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array96, array97)
5998: stepName = "relation12.FixedOffset"
5999: relation12.FixedOffset = True
6000: stepName = "relation12.Offset"
6001: relation12.Offset = 0.0
6002: stepName = "relation12.NormalsAligned"
6003: relation12.NormalsAligned = True
6004: stepName = "helpers.CheckJoint"
6005: CheckJoint(relation12, "planar", 0.0, 0.0, True)
6006: stepName = "helpers.CheckAssembly"
6007: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
6009: stepName = "helpers.Dependency"
6010: filename1 = Dependency("P01a")
6011: stepName = "doc.Occurrences.AddByFilename"
6012: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6013: stepName = "helpers.ClearInitialRelations"
6014: ClearInitialRelations(occurrence2)
6015: stepName = "occurrence2.PutTransform"
6016: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6017: stepName = "doc.Relations3d.AddGround"
6018: ground3 = doc.Relations3d.AddGround(occurrence2)
6019: stepName = "helpers.Dependency"
6020: filename4 = Dependency("P02a")
6021: stepName = "doc.Occurrences.AddByFilename"
6022: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6023: stepName = "helpers.ClearInitialRelations"
6024: ClearInitialRelations(occurrence5)
6025: stepName = "occurrence5.PutTransform"
6026: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6027: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6028: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6029: stepName = "helpers.FaceAt"
6030: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6031: stepName = "doc.CreateReference"
6032: reference8 = doc.CreateReference(occurrence5, face7)
6033: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6034: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6035: stepName = "helpers.FaceAt"
6036: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6037: stepName = "doc.CreateReference"
6038: reference11 = doc.CreateReference(occurrence2, face10)
6039: stepName = "doc.Relations3d.AddPlanar"
6040: array98 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6041: array99 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6042: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array98, array99)
6043: stepName = "relation12.FixedOffset"
6044: relation12.FixedOffset = True
6045: stepName = "relation12.Offset"
6046: relation12.Offset = 0.005
6047: stepName = "relation12.NormalsAligned"
6048: relation12.NormalsAligned = True
6049: stepName = "helpers.CheckJoint"
6050: CheckJoint(relation12, "planar", 0.005, 0.0, True)
6051: stepName = "helpers.CheckAssembly"
6052: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
6054: stepName = "helpers.Dependency"
6055: filename1 = Dependency("P01a")
6056: stepName = "doc.Occurrences.AddByFilename"
6057: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6058: stepName = "helpers.ClearInitialRelations"
6059: ClearInitialRelations(occurrence2)
6060: stepName = "occurrence2.PutTransform"
6061: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6062: stepName = "doc.Relations3d.AddGround"
6063: ground3 = doc.Relations3d.AddGround(occurrence2)
6064: stepName = "helpers.Dependency"
6065: filename4 = Dependency("P02a")
6066: stepName = "doc.Occurrences.AddByFilename"
6067: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6068: stepName = "helpers.ClearInitialRelations"
6069: ClearInitialRelations(occurrence5)
6070: stepName = "occurrence5.PutTransform"
6071: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6072: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6073: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6074: stepName = "helpers.FaceAt"
6075: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6076: stepName = "doc.CreateReference"
6077: reference8 = doc.CreateReference(occurrence2, face7)
6078: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6079: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6080: stepName = "helpers.FaceAt"
6081: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6082: stepName = "doc.CreateReference"
6083: reference11 = doc.CreateReference(occurrence5, face10)
6084: stepName = "doc.Relations3d.AddAngular"
6085: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
6086: stepName = "helpers.CheckJoint"
6087: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
6088: stepName = "helpers.CheckAssembly"
6089: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
6091: stepName = "helpers.Dependency"
6092: filename1 = Dependency("P01a")
6093: stepName = "doc.Occurrences.AddByFilename"
6094: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6095: stepName = "helpers.ClearInitialRelations"
6096: ClearInitialRelations(occurrence2)
6097: stepName = "occurrence2.PutTransform"
6098: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6099: stepName = "doc.Relations3d.AddGround"
6100: ground3 = doc.Relations3d.AddGround(occurrence2)
6101: stepName = "helpers.Dependency"
6102: filename4 = Dependency("P02a")
6103: stepName = "doc.Occurrences.AddByFilename"
6104: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6105: stepName = "helpers.ClearInitialRelations"
6106: ClearInitialRelations(occurrence5)
6107: stepName = "occurrence5.PutTransform"
6108: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6109: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6110: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6111: stepName = "helpers.FaceAt"
6112: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6113: stepName = "doc.CreateReference"
6114: reference8 = doc.CreateReference(occurrence2, face7)
6115: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6116: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6117: stepName = "helpers.FaceAt"
6118: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6119: stepName = "doc.CreateReference"
6120: reference11 = doc.CreateReference(occurrence5, face10)
6121: stepName = "doc.Relations3d.AddAngular"
6122: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
6123: stepName = "helpers.CheckJoint"
6124: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
6125: stepName = "helpers.CheckAssembly"
6126: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
6128: stepName = "helpers.Dependency"
6129: filename1 = Dependency("P03a")
6130: stepName = "doc.Occurrences.AddByFilename"
6131: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6132: stepName = "helpers.ClearInitialRelations"
6133: ClearInitialRelations(occurrence2)
6134: stepName = "occurrence2.PutTransform"
6135: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6136: stepName = "doc.Relations3d.AddGround"
6137: ground3 = doc.Relations3d.AddGround(occurrence2)
6138: stepName = "helpers.Dependency"
6139: filename4 = Dependency("P16a")
6140: stepName = "doc.Occurrences.AddByFilename"
6141: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6142: stepName = "helpers.ClearInitialRelations"
6143: ClearInitialRelations(occurrence5)
6144: stepName = "occurrence5.PutTransform"
6145: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6146: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6147: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6148: stepName = "helpers.CurvedEdgeAt"
6149: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6150: stepName = "doc.CreateReference"
6151: reference8 = doc.CreateReference(occurrence5, edge7)
6152: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6153: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6154: stepName = "helpers.CurvedEdgeAt"
6155: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6156: stepName = "doc.CreateReference"
6157: reference11 = doc.CreateReference(occurrence2, edge10)
6158: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6159: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6160: stepName = "helpers.FaceAt"
6161: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6162: stepName = "doc.CreateReference"
6163: reference14 = doc.CreateReference(occurrence5, face13)
6164: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6165: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6166: stepName = "helpers.FaceAt"
6167: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6168: stepName = "doc.CreateReference"
6169: reference17 = doc.CreateReference(occurrence2, face16)
6170: stepName = "doc.Relations3d.AddAxial"
6171: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6172: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6173: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6174: stepName = "helpers.FaceAt"
6175: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6176: stepName = "doc.CreateReference"
6177: reference21 = doc.CreateReference(occurrence5, face20)
6178: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6179: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6180: stepName = "helpers.FaceAt"
6181: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6182: stepName = "doc.CreateReference"
6183: reference24 = doc.CreateReference(occurrence2, face23)
6184: stepName = "doc.Relations3d.AddPlanar"
6185: array100 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6186: array101 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6187: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array100, array101)
6188: stepName = "relation25.FixedOffset"
6189: relation25.FixedOffset = True
6190: stepName = "relation25.Offset"
6191: relation25.Offset = 0.0
6192: stepName = "relation25.NormalsAligned"
6193: relation25.NormalsAligned = False
6194: stepName = "helpers.CheckJoint"
6195: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6196: stepName = "helpers.CheckJoint"
6197: CheckJoint(relation25, "planar", 0.0, 0.0, False)
6198: stepName = "helpers.CheckAssembly"
6199: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
6201: stepName = "helpers.Dependency"
6202: filename1 = Dependency("P03a")
6203: stepName = "doc.Occurrences.AddByFilename"
6204: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6205: stepName = "helpers.ClearInitialRelations"
6206: ClearInitialRelations(occurrence2)
6207: stepName = "occurrence2.PutTransform"
6208: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6209: stepName = "doc.Relations3d.AddGround"
6210: ground3 = doc.Relations3d.AddGround(occurrence2)
6211: stepName = "helpers.Dependency"
6212: filename4 = Dependency("P16a")
6213: stepName = "doc.Occurrences.AddByFilename"
6214: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6215: stepName = "helpers.ClearInitialRelations"
6216: ClearInitialRelations(occurrence5)
6217: stepName = "occurrence5.PutTransform"
6218: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6219: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6220: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6221: stepName = "helpers.CurvedEdgeAt"
6222: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6223: stepName = "doc.CreateReference"
6224: reference8 = doc.CreateReference(occurrence5, edge7)
6225: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6226: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6227: stepName = "helpers.CurvedEdgeAt"
6228: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6229: stepName = "doc.CreateReference"
6230: reference11 = doc.CreateReference(occurrence2, edge10)
6231: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6232: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6233: stepName = "helpers.FaceAt"
6234: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6235: stepName = "doc.CreateReference"
6236: reference14 = doc.CreateReference(occurrence5, face13)
6237: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6238: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6239: stepName = "helpers.FaceAt"
6240: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6241: stepName = "doc.CreateReference"
6242: reference17 = doc.CreateReference(occurrence2, face16)
6243: stepName = "doc.Relations3d.AddAxial"
6244: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6245: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6246: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6247: stepName = "helpers.FaceAt"
6248: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6249: stepName = "doc.CreateReference"
6250: reference21 = doc.CreateReference(occurrence5, face20)
6251: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6252: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6253: stepName = "helpers.FaceAt"
6254: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6255: stepName = "doc.CreateReference"
6256: reference24 = doc.CreateReference(occurrence2, face23)
6257: stepName = "doc.Relations3d.AddPlanar"
6258: array102 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6259: array103 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6260: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array102, array103)
6261: stepName = "relation25.FixedOffset"
6262: relation25.FixedOffset = True
6263: stepName = "relation25.Offset"
6264: relation25.Offset = 0.002
6265: stepName = "relation25.NormalsAligned"
6266: relation25.NormalsAligned = False
6267: stepName = "helpers.CheckJoint"
6268: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6269: stepName = "helpers.CheckJoint"
6270: CheckJoint(relation25, "planar", 0.002, 0.0, False)
6271: stepName = "helpers.CheckAssembly"
6272: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
6274: stepName = "helpers.Dependency"
6275: filename1 = Dependency("P01a")
6276: stepName = "doc.Occurrences.AddByFilename"
6277: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6278: stepName = "helpers.ClearInitialRelations"
6279: ClearInitialRelations(occurrence2)
6280: stepName = "occurrence2.PutTransform"
6281: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6282: stepName = "doc.Relations3d.AddGround"
6283: ground3 = doc.Relations3d.AddGround(occurrence2)
6284: stepName = "helpers.Dependency"
6285: filename4 = Dependency("P16a")
6286: stepName = "doc.Occurrences.AddByFilename"
6287: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6288: stepName = "helpers.ClearInitialRelations"
6289: ClearInitialRelations(occurrence5)
6290: stepName = "occurrence5.PutTransform"
6291: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6292: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6293: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6294: stepName = "helpers.FaceAt"
6295: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6296: stepName = "doc.CreateReference"
6297: reference8 = doc.CreateReference(occurrence5, face7)
6298: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6299: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6300: stepName = "helpers.FaceAt"
6301: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6302: stepName = "doc.CreateReference"
6303: reference11 = doc.CreateReference(occurrence2, face10)
6304: stepName = "doc.Relations3d.AddTangent"
6305: array104 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6306: array105 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6307: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array104, array105, 0.0, True)
6308: stepName = "helpers.CheckJoint"
6309: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6310: stepName = "helpers.CheckAssembly"
6311: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
6313: stepName = "helpers.Dependency"
6314: filename1 = Dependency("P01a")
6315: stepName = "doc.Occurrences.AddByFilename"
6316: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6317: stepName = "helpers.ClearInitialRelations"
6318: ClearInitialRelations(occurrence2)
6319: stepName = "occurrence2.PutTransform"
6320: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6321: stepName = "doc.Relations3d.AddGround"
6322: ground3 = doc.Relations3d.AddGround(occurrence2)
6323: stepName = "helpers.Dependency"
6324: filename4 = Dependency("P16a")
6325: stepName = "doc.Occurrences.AddByFilename"
6326: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6327: stepName = "helpers.ClearInitialRelations"
6328: ClearInitialRelations(occurrence5)
6329: stepName = "occurrence5.PutTransform"
6330: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6331: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6332: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6333: stepName = "helpers.FaceAt"
6334: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6335: stepName = "doc.CreateReference"
6336: reference8 = doc.CreateReference(occurrence5, face7)
6337: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6338: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6339: stepName = "helpers.FaceAt"
6340: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6341: stepName = "doc.CreateReference"
6342: reference11 = doc.CreateReference(occurrence2, face10)
6343: stepName = "doc.Relations3d.AddTangent"
6344: array106 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6345: array107 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6346: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array106, array107, 0.0, False)
6347: stepName = "helpers.CheckJoint"
6348: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6349: stepName = "helpers.CheckAssembly"
6350: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
6352: stepName = "helpers.Dependency"
6353: filename1 = Dependency("P01a")
6354: stepName = "doc.Occurrences.AddByFilename"
6355: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6356: stepName = "helpers.ClearInitialRelations"
6357: ClearInitialRelations(occurrence2)
6358: stepName = "occurrence2.PutTransform"
6359: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6360: stepName = "doc.Relations3d.AddGround"
6361: ground3 = doc.Relations3d.AddGround(occurrence2)
6362: stepName = "helpers.Dependency"
6363: filename4 = Dependency("P02a")
6364: stepName = "doc.Occurrences.AddByFilename"
6365: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6366: stepName = "helpers.ClearInitialRelations"
6367: ClearInitialRelations(occurrence5)
6368: stepName = "occurrence5.PutTransform"
6369: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6370: stepName = "helpers.CheckAssembly"
6371: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
6373: stepName = "helpers.Dependency"
6374: filename1 = Dependency("P01a")
6375: stepName = "doc.Occurrences.AddByFilename"
6376: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6377: stepName = "helpers.ClearInitialRelations"
6378: ClearInitialRelations(occurrence2)
6379: stepName = "occurrence2.PutTransform"
6380: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6381: stepName = "doc.Relations3d.AddGround"
6382: ground3 = doc.Relations3d.AddGround(occurrence2)
6383: stepName = "helpers.Dependency"
6384: filename4 = Dependency("P02a")
6385: stepName = "doc.Occurrences.AddByFilename"
6386: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6387: stepName = "helpers.ClearInitialRelations"
6388: ClearInitialRelations(occurrence5)
6389: stepName = "occurrence5.PutTransform"
6390: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6391: stepName = "helpers.CheckAssembly"
6392: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
6394: stepName = "helpers.Dependency"
6395: filename1 = Dependency("P01a")
6396: stepName = "doc.Occurrences.AddByFilename"
6397: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6398: stepName = "helpers.ClearInitialRelations"
6399: ClearInitialRelations(occurrence2)
6400: stepName = "occurrence2.PutTransform"
6401: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6402: stepName = "doc.Relations3d.AddGround"
6403: ground3 = doc.Relations3d.AddGround(occurrence2)
6404: stepName = "helpers.Dependency"
6405: filename4 = Dependency("P02a")
6406: stepName = "doc.Occurrences.AddByFilename"
6407: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6408: stepName = "helpers.ClearInitialRelations"
6409: ClearInitialRelations(occurrence5)
6410: stepName = "occurrence5.PutTransform"
6411: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6412: stepName = "helpers.AssemblyState"
6413: array108 = TypedArray("Occurrence", New Object() {occurrence5})
6414: AssemblyState(doc, array108, "second", "master", True)
6415: stepName = "helpers.CheckAssembly"
6416: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
6418: stepName = "helpers.Dependency"
6419: filename1 = Dependency("P01a")
6420: stepName = "doc.Occurrences.AddByFilename"
6421: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6422: stepName = "helpers.ClearInitialRelations"
6423: ClearInitialRelations(occurrence2)
6424: stepName = "occurrence2.PutTransform"
6425: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6426: stepName = "doc.Relations3d.AddGround"
6427: ground3 = doc.Relations3d.AddGround(occurrence2)
6428: stepName = "helpers.Dependency"
6429: filename4 = Dependency("P02a")
6430: stepName = "doc.Occurrences.AddByFilename"
6431: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6432: stepName = "helpers.ClearInitialRelations"
6433: ClearInitialRelations(occurrence5)
6434: stepName = "occurrence5.PutTransform"
6435: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6436: stepName = "helpers.AssemblyState"
6437: array109 = TypedArray("Occurrence", New Object() {occurrence5})
6438: AssemblyState(doc, array109, "second", "second", True)
6439: stepName = "helpers.CheckAssembly"
6440: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
6442: stepName = "helpers.Dependency"
6443: filename1 = Dependency("P01a")
6444: stepName = "doc.Occurrences.AddByFilename"
6445: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6446: stepName = "helpers.ClearInitialRelations"
6447: ClearInitialRelations(occurrence2)
6448: stepName = "occurrence2.PutTransform"
6449: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6450: stepName = "doc.Relations3d.AddGround"
6451: ground3 = doc.Relations3d.AddGround(occurrence2)
6452: stepName = "helpers.Dependency"
6453: filename4 = Dependency("P02a")
6454: stepName = "doc.Occurrences.AddByFilename"
6455: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6456: stepName = "helpers.ClearInitialRelations"
6457: ClearInitialRelations(occurrence5)
6458: stepName = "occurrence5.PutTransform"
6459: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6460: stepName = "helpers.AssemblyState"
6461: array110 = TypedArray("Occurrence", New Object() {occurrence5})
6462: AssemblyState(doc, array110, "View1", "Default", False)
6463: stepName = "helpers.CheckAssembly"
6464: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
6466: stepName = "helpers.Dependency"
6467: filename1 = Dependency("P01a")
6468: stepName = "doc.Occurrences.AddByFilename"
6469: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6470: stepName = "helpers.ClearInitialRelations"
6471: ClearInitialRelations(occurrence2)
6472: stepName = "occurrence2.PutTransform"
6473: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6474: stepName = "doc.Relations3d.AddGround"
6475: ground3 = doc.Relations3d.AddGround(occurrence2)
6476: stepName = "helpers.Dependency"
6477: filename4 = Dependency("P02a")
6478: stepName = "doc.Occurrences.AddByFilename"
6479: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6480: stepName = "helpers.ClearInitialRelations"
6481: ClearInitialRelations(occurrence5)
6482: stepName = "occurrence5.PutTransform"
6483: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6484: stepName = "helpers.AssemblyState"
6485: array111 = TypedArray("Occurrence", New Object() {occurrence5})
6486: AssemblyState(doc, array111, "View1", "View1", False)
6487: stepName = "helpers.CheckAssembly"
6488: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
6490: stepName = "helpers.Dependency"
6491: filename1 = Dependency("P01a")
6492: stepName = "doc.Occurrences.AddByFilename"
6493: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6494: stepName = "helpers.ClearInitialRelations"
6495: ClearInitialRelations(occurrence2)
6496: stepName = "occurrence2.PutTransform"
6497: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6498: stepName = "doc.Relations3d.AddGround"
6499: ground3 = doc.Relations3d.AddGround(occurrence2)
6500: stepName = "helpers.Dependency"
6501: filename4 = Dependency("P02a")
6502: stepName = "doc.Occurrences.AddByFilename"
6503: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6504: stepName = "helpers.ClearInitialRelations"
6505: ClearInitialRelations(occurrence5)
6506: stepName = "occurrence5.PutTransform"
6507: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6508: stepName = "helpers.ApplyAppearance"
6509: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
6510: stepName = "helpers.CheckAssembly"
6511: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
6513: stepName = "helpers.Dependency"
6514: filename1 = Dependency("P01a")
6515: stepName = "doc.Occurrences.AddByFilename"
6516: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6517: stepName = "helpers.ClearInitialRelations"
6518: ClearInitialRelations(occurrence2)
6519: stepName = "occurrence2.PutTransform"
6520: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6521: stepName = "doc.Relations3d.AddGround"
6522: ground3 = doc.Relations3d.AddGround(occurrence2)
6523: stepName = "helpers.Dependency"
6524: filename4 = Dependency("P02a")
6525: stepName = "doc.Occurrences.AddByFilename"
6526: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6527: stepName = "helpers.ClearInitialRelations"
6528: ClearInitialRelations(occurrence5)
6529: stepName = "occurrence5.PutTransform"
6530: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6531: stepName = "helpers.ApplyAppearance"
6532: ApplyAppearance(doc, occurrence2, "green", "occurrence")
6533: stepName = "helpers.CheckAssembly"
6534: CheckAssembly(doc, 2, 1, 0)
            Case Else
6536: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
6539: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
6540: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
6551: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
6554: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
6555: If Cache.ContainsKey(name) Then Return Cache(name)
6556: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
6557: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
6559: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":62831.85,"bbox":[[-30,-30,0],[30,30,40]]}},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":47123.89,"bbox":[[null,null,0],[null,null,40]],"hints":[{"bbox":[[null,null,-40],[null,null,0]],"text":"It sits below the XY plane (upside down). Fig. 2 shows how to keep it above."}]}},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5991.42,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5982.83,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5961.36,"text":"Both edges look like R3, so it was probably made from P04b. Open P04a (R2), add the second edge to the same fillet, and Save As P04c."}]}},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"How the radius changes between the two ends is up to the app, so we compare the volume by hand (about 5990.7 mm\u00b3 if the radius grows evenly from R1 at the bottom to R3 at the top)."}},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"By symmetry, the evenly varying fillet has the same volume as P04d (about 5990.7 mm\u00b3), so we compare the volume by hand."}},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5990,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5977.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip swaps the 1 and the 2 between the faces, so its numbers match your P05c on purpose; we check by hand that the 2 is on the other face. P05d must not be the same as P05c.","hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip moves the 2 to the other face, so its numbers match your P05e on purpose; we check by hand that the 2 runs along the other face. P05f must not be the same as P05e.","hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2098.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2672,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11623.01,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11497.35,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13288.94,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13006.19,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6250,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6300,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":825.71}},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1290.17}},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,30]]}},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,40]]}},{"id":"P12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"size":[20,30,10]}},{"id":"P12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9375,"size":[25,30,12.5]}},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,15],[5,5,20]]}},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,20],[5,5,25]]}},{"id":"P14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":299.43}},{"id":"P14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":318.09}},{"id":"P15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"size":[5,5,20]}},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":12000,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2.5,"bend_radius":1,"k_factor":0.44},"volume":15000,"bbox":[[0,0,0],[100,60,2.5]]}},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16428.32,"bbox":[[0,0,0],[100,null,25]]}},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02h","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]],"manual":"The relief depth doesn't change this part's shape, so we check the setting in the file by hand."}},{"id":"S02i","scripted":false,"why_not":"Installed ordered Flange has no bend-transition choice: Flange/Flanges type-library inventory has no member or argument; COM BendTransition setter probe rejected the member (2026 CE)","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."}},{"id":"S03a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03f","scripted":false,"why_not":"Probed 2026 CE full-width/default round bend relief with the specified circular corner relief leaves this twin identical to S03a (volume, faces, bounds and vertex fingerprint); cannot satisfy differs_from while preserving the requested defaults","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S04a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8}},{"id":"S04b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":17027.88}},{"id":"S04c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A double hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A teardrop hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A rolled hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8,"manual":"Folding the hem the other way keeps the same size and volume, so we check the direction in the file by hand."}},{"id":"S04g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A longer hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S05a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}],"flat":[116.95,76.95]}},{"id":"S06a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief width doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S06d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief shape doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S07a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11996.14,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11989.27,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11984.55,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11943.45,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11830.35,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]],"flat":[100,60]}},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}}]
'@
[SolidEdgeFixtureBuilder]::Run($OutputFolder, $designs)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = [SolidEdgeFixtureBuilder]::RunFolder
[IO.Compression.ZipFile]::CreateFromDirectory($run, ($run + '.zip'), [IO.Compression.CompressionLevel]::Optimal, $true)
Write-Output ('Output folder: ' + $run)
Write-Output ($run + '.zip')
