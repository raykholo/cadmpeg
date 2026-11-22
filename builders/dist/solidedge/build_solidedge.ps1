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
    Public Const BuilderVersion As String = "2026.11.22.2"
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
    Private Function InvokeMultiEdgeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
386: Dim method As System.Reflection.MethodInfo = ApiType("MultiEdgeFlanges").GetMethod("Add")
387: If method Is Nothing Then Throw New Exception("Installed MultiEdgeFlanges.Add signature missing")
388: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Private Function OffsetWidth(ByVal edge As Object, ByVal firstOffset As Double, ByVal secondOffset As Double) As Double
391: Dim start(2), finish(2) As Double
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
394: Dim span As Double = Math.Sqrt((finish(0) - start(0)) ^ 2 + (finish(1) - start(1)) ^ 2 + (finish(2) - start(2)) ^ 2)
395: If span - firstOffset - secondOffset <= 0 Then Throw New Exception("Flange offsets leave no width on an edge of " & CStr(span) & " m")
396: Return span - firstOffset - secondOffset
    End Function
    Private Function InvokeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
399: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
400: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Public Sub DiagnoseFlange(ByVal output As String)
        Directory.CreateDirectory(output)
        RunFolder = output
405: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        InitializeInterop(app)
407: Dim alerts As Boolean = CBool(app.DisplayAlerts)
408: Dim methods As New List(Of System.Reflection.MethodInfo)()
        Try
            app.DisplayAlerts = False
            LogMessage("BEGIN flange diagnostic; volumes m^3; endpoints and ranges m; fresh document per attempt")
            ' Inventory first, including all creation members on Flanges and any flange member on Models.
            For Each owner As String In New String() {"Flanges", "Models", "EdgebarFeatures"}
                Try
415: Dim found As Integer = 0
                    For Each method As System.Reflection.MethodInfo In ApiType(owner).GetMethods()
417: If method.Name.IndexOf("Flange", StringComparison.OrdinalIgnoreCase) < 0 AndAlso Not (owner = "Flanges" AndAlso method.Name.StartsWith("Add")) Then Continue For
                        found += 1
419: Dim parameters As New List(Of String)()
                        For Each p As System.Reflection.ParameterInfo In method.GetParameters()
                            parameters.Add(p.Name & ":" & p.ParameterType.ToString() & If(p.IsOptional, " optional", " required"))
                        Next
                        LogMessage("INSTALLED " & owner & "." & method.Name & "(" & String.Join(", ", parameters.ToArray()) & ") -> " & method.ReturnType.ToString())
424: If method.Name.StartsWith("Add") Then methods.Add(method)
                    Next
                    LogMessage(owner & " matching methods=" & CStr(found))
                Catch ex As Exception
                    LogMessage(owner & " inventory unavailable: " & SafeError(ex))
                End Try
            Next
            ' Eight straight perimeter edges: four at z=.002 and four at z=0.
432: Dim corners As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
433: Dim attempt As Integer = 0
            For Each method As System.Reflection.MethodInfo In methods
            For Each z As Double In New Double() {0.002, 0.0}
            For edgeIndex As Integer = 0 To 3
            For Each side As String In New String() {"igLeft", "igRight"}
            For Each thickness As String In New String() {"igLeft", "igRight", "missing"}
            For Each recompute As Boolean In New Boolean() {False, True}
                attempt += 1
441: Dim doc As Object = Nothing, model As Object = Nothing, flange As Object = Nothing
442: Dim label As String = "case=" & CStr(attempt) & " " & method.DeclaringType.Name & "." & method.Name & " edge=" & CStr(edgeIndex) & " z=" & CStr(z) & " side=" & side & " thickness=" & thickness & " recompute=" & CStr(recompute)
                LogMessage(label)
                Try
                    model = DiagnosticBaseTab(app, doc)
                    DiagnosticReadings(doc, model, Nothing, "before")
447: Dim j As Integer = (edgeIndex + 1) Mod 4
448: Dim x As Double = (corners(edgeIndex, 0) + corners(j, 0)) / 2
449: Dim y As Double = (corners(edgeIndex, 1) + corners(j, 1)) / 2
450: Dim edge As Object = EdgeAt(model, x, y, z, If(edgeIndex Mod 2 = 0, 0, 1))
451: Dim a(2), b(2) As Double
                    edge.StartVertex.GetPointData(a)
                    edge.EndVertex.GetPointData(b)
                    LogMessage("selected endpoints(m)=" & String.Join(",", Array.ConvertAll(a, Function(v) CStr(v))) & " -> " & String.Join(",", Array.ConvertAll(b, Function(v) CStr(v))))
455: Dim face As Object = FaceAt(model, x, y, z, 0, 0, If(z > 0, 1, -1))
456: Dim matchPlane As Object = Nothing
457: If method.Name = "AddByMatchFace" Then
458: Dim axis As Integer = If(edgeIndex Mod 2 = 0, 1, 0)
459: Dim base As Object = BasePlane(doc, If(axis = 1, "XZ", "YZ"))
460: Dim location As Double = If(axis = 1, y, x)
461: Dim sign As Integer = If(edgeIndex = 0 OrElse edgeIndex = 3, -1, 1)
462: Dim offset As Double = location + sign * 0.02
                        matchPlane = doc.RefPlanes.AddParallelByDistance(base, Math.Abs(offset), PlaneSide(base, axis, If(offset >= 0, 2, 1)))
                        LogMessage("MatchFace reference plane offset(m)=" & CStr(offset))
                    End If
466: Dim owner As Object = Nothing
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
478: Dim args As Object() = DiagnosticArguments(method, edge, face, matchPlane, side, thickness)
                    Try
                        flange = method.Invoke(owner, args)
                        LogMessage("creation returned " & If(flange Is Nothing, "Nothing", "object"))
                    Catch ex As Exception
                        LogMessage("creation failed: " & SafeError(ex))
                    End Try
485: If recompute Then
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
497: If doc IsNot Nothing Then
                        Try
499: doc.Close(False, System.Reflection.Missing.Value, False)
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
519: Dim normal(2), root(2) As Double
520: Dim plane As Object = planes.GetValue(i)
521: plane.GetNormal(normal)
522: plane.GetRootPoint(root)
            LogMessage("Loft section " & CStr(i) & " root(m)=" & String.Join(",", Array.ConvertAll(root, Function(v) CStr(v))) & " normal=" & String.Join(",", Array.ConvertAll(normal, Function(v) CStr(v))))
            For j As Integer = 0 To i - 1
525: Dim otherNormal(2), otherRoot(2) As Double
526: Dim other As Object = planes.GetValue(j)
                other.GetNormal(otherNormal)
                other.GetRootPoint(otherRoot)
529: Dim dot As Double = 0, distance As Double = 0
                For k As Integer = 0 To 2
                    dot += normal(k) * otherNormal(k)
                    distance += normal(k) * (root(k) - otherRoot(k))
                Next
534: If Math.Abs(dot) > 0.999999 AndAlso Math.Abs(distance) < 0.0000001 Then Throw New Exception("Coincident loft section planes")
            Next
        Next
    End Sub

    Private Function BodyVolume(ByVal doc As Object) As Double
540: Dim total As Double = 0
        For i As Integer = 1 To doc.Models.Count
542: Dim volume As Double = CDbl(doc.Models.Item(i).Body.Volume)
543: If Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid body volume")
            total += volume
        Next
546: Return total
    End Function
    Private Sub CheckFeature(ByVal doc As Object, ByVal feature As Object, ByVal before As Double, ByVal effect As String, ByVal label As String, ByVal isModel As Boolean)
        ' Real Solid Edge 2026: reading Status (or a Model's Features) on a good feature can raise E_FAIL, and
        ' Status codes vary by feature type. The volume change is the dependable signal: a feature that leaves
        ' the body unchanged (or an additive one that does not add) is a silent failure.
552: If feature Is Nothing Then Throw New Exception(label & ": returned no feature")
553: Dim after As Double = BodyVolume(doc)
554: Dim tolerance As Double = Math.Max(0.000000000000001, Math.Abs(before) * 0.000000001)
555: If Math.Abs(after - before) <= tolerance OrElse (effect = "add" AndAlso after <= before + tolerance) Then Throw New Exception(label & ": feature changed nothing or did not add material; volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
556: If label = "model.MultiEdgeFlanges.Add" OrElse label = "model.Flanges.Add" Then
557: Dim low(2), high(2) As Double
            doc.Models.Item(1).Body.GetRange(low, high)
559: If (flangeDirection = "+Z" AndAlso high(2) <= flangeBeforeHigh(2) + 0.0000001) OrElse (flangeDirection = "-Z" AndAlso low(2) >= flangeBeforeLow(2) - 0.0000001) Then Throw New Exception(label & ": flange did not grow in requested direction " & flangeDirection)
        End If
    End Sub
    Private flangeBeforeLow(2), flangeBeforeHigh(2) As Double
    Private flangeDirection As String
    Private Function FlangeDiagnostic(ByVal model As Object, ByVal direction As String, ByVal edge As Object, ByVal side As Object, ByVal height As Double, ByVal radius As Double, ByVal neutral As Double, ByVal angle As Double) As Object
565: Dim start(2), finish(2) As Double
        flangeDirection = direction
        model.Body.GetRange(flangeBeforeLow, flangeBeforeHigh)
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        flangeDiagnosticText = "MultiEdgeFlanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); side=" & CStr(side) & ", length(m)=" & CStr(height) & ", radius and neutral factor taken from the document rules (" & CStr(radius) & ", " & CStr(neutral) & "), angle(rad)=" & CStr(angle) & ", one edge"
571: Dim method As System.Reflection.MethodInfo = ApiType("MultiEdgeFlanges").GetMethod("Add")
572: If method Is Nothing Then Throw New Exception("Installed MultiEdgeFlanges.Add signature missing")
573: If method.GetParameters().Length <> 26 Then Throw New Exception("Installed MultiEdgeFlanges.Add has " & CStr(method.GetParameters().Length) & " parameters; expected 26")
574: If height <= 0 Then Throw New Exception("FlangeLength must be positive metres")
575: Return Nothing
    End Function
    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
579: If side = 3 Then Return side
580: Dim normal(2) As Double
581: plane.GetNormal(normal)
582: If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
583: Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
585: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
591: Dim u, v As Double
592: profile.Convert3DCoordinate(x, y, z, u, v)
593: Return If(index = 0, u, v)
        Catch ex As Exception
595: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
602: Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
603: Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
605: Dim candidate As Object = doc.RefPlanes.Item(i)
606: Dim normal(2), root(2) As Double
607: candidate.GetNormal(normal)
608: candidate.GetRootPoint(root)
609: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
611: If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
612: Return matches(0)
        Catch ex As Exception
614: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
620: If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
621: Return matches(0)
        Catch ex As Exception
623: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
629: Dim matches As New List(Of Object)()
630: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
632: Dim face As Object = faces.Item(i)
633: Dim low(2), high(2) As Double
634: Dim points() As Double = {x, y, z}
635: face.GetRange(low, high)
636: Dim inside As Boolean = True
            For k As Integer = 0 To 2
638: If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
640: If inside Then
641: Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
643: Dim flags(0) As Integer
644: Dim onFace(0) As Boolean
645: face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
646: face.GetNormal(1, parameters, normal)
647: face.GetPointAtParam(1, parameters, evaluated)
648: face.GetParamOnFace(1, parameters, onFace)
649: Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
650: If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
653: Return Unique(matches, "face")
        Catch ex As Exception
655: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
661: Dim matches As New List(Of Object)()
662: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
664: Dim edge As Object = edges.Item(i)
665: Dim low(2), high(2) As Double
666: Dim point() As Double = {x, y, z}
667: edge.GetRange(low, high)
668: Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
670: If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
671: If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
673: If fits Then matches.Add(edge)
        Next
675: Return Unique(matches, "straight edge")
        Catch ex As Exception
677: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
683: Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
685: Dim p(2) As Double
686: vertex.GetPointData(p)
687: If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
689: Return Unique(matches, "vertex")
        Catch ex As Exception
691: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
696: Dim matches As New List(Of Object)()
697: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
699: Dim face As Object = faces.Item(i)
700: Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
702: If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
708: Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
714: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
715: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
716: Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
717: Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
718: If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
719: Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
721: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
727: Dim low(2), high(2) As Double
728: face.GetRange(low, high)
729: Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
731: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
737: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
738: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
739: If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
741: If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
743: Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
745: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private jointRecords As New List(Of Object)()
    Private Sub CheckJoint(ByVal relation As Object, ByVal kind As String, ByVal offset As Double, ByVal angle As Double, ByVal aligned As Boolean)
752: Dim status As Integer=CInt(relation.Status), detailed As Integer=CInt(relation.DetailedStatus)
753: Dim record As New Dictionary(Of String,Object) From {{"kind",kind},{"status",status},{"detailed_status",detailed}}
        jointRecords.Add(record)
755: Dim misses As New List(Of String)()
        CompareNumber(misses,"joint status",status,ApiConstant("Relation3dStatusConstants","igRelation3dStatusSolved"),0)
        CompareNumber(misses,"joint detailed status",detailed,ApiConstant("Relation3dDetailedStatusConstants","igRelation3dDetailedStatusSolved"),0)
758: Dim topology1 As Boolean=False,topology2 As Boolean=False
759: Dim element1 As Object=relation.GetElement1(topology1),element2 As Object=relation.GetElement2(topology2)
        record("references")=New Boolean(){element1 IsNot Nothing,element2 IsNot Nothing}
761: If element1 Is Nothing OrElse element2 Is Nothing OrElse relation.Occurrence1 Is Nothing OrElse relation.Occurrence2 Is Nothing Then misses.Add("joint must retain two occurrence geometry references")
762: If kind="planar" Then
            record("offset_mm")=CDbl(relation.Offset)*1000
            record("normals_aligned")=CBool(relation.NormalsAligned)
            CompareNumber(misses,"joint offset mm",record("offset_mm"),offset*1000,LengthTolerance)
766: If CBool(record("normals_aligned"))<>aligned Then misses.Add("joint normal alignment: measured " & CStr(record("normals_aligned")) & ", expected " & CStr(aligned))
        ElseIf kind="angular" Then
            record("angle_deg")=CDbl(relation.Angle)*180/Math.PI
            CompareNumber(misses,"joint angle deg",record("angle_deg"),angle*180/Math.PI,0.01)
        End If
771: If misses.Count>0 Then
772: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub
    Private Sub CheckAssembly(ByVal doc As Object, ByVal components As Integer, ByVal relations As Integer, ByVal joints As Integer)
778: Dim misses As New List(Of String)()
        CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
        CompareNumber(misses,"assembly relationships",doc.Relations3d.Count,relations,0)
        CompareNumber(misses,"assembly joints",jointRecords.Count,joints,0)
782: If misses.Count>0 Then
783: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub

    Private Function CurvedEdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal tx As Double, ByVal ty As Double, ByVal tz As Double) As Object
790: Dim matches As New List(Of Object)()
791: Dim edges As Object=model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(edges.Count)
793: Dim edge As Object=edges.Item(i)
794: If Not CBool(edge.IsClosed) Then Continue For
795: Dim points() As Double={x,y,z}, guess(0), deviations(0), parameters(0), evaluated(2), tangent(2) As Double
796: Dim flags(0) As Integer
            deviations(0)=0.0000001
798: edge.GetParamAtPoint(1,points,guess,deviations,parameters,flags)
799: edge.GetPointAtParam(1,parameters,evaluated)
800: edge.GetTangent(1,parameters,tangent)
801: Dim distance As Double=Math.Sqrt((evaluated(0)-x)^2+(evaluated(1)-y)^2+(evaluated(2)-z)^2)
802: Dim norm As Double=Math.Sqrt(tangent(0)^2+tangent(1)^2+tangent(2)^2)*Math.Sqrt(tx^2+ty^2+tz^2)
803: If flags(0)=0 AndAlso distance<0.0000001 AndAlso norm>0 AndAlso Math.Abs(tangent(0)*tx+tangent(1)*ty+tangent(2)*tz)/norm>0.999999 Then matches.Add(edge)
        Next
805: Return Unique(matches,"closed curved edge")
    End Function
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
808: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
810: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
813: BlankProperties(doc)
        doc.Save()
815: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
818: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
827: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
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
841: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
847: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
848: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
849: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
852: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
853: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
854: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
855: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,m,m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
857: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
858: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
859: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
860: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
861: Dim width As Double=-1
862: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
863: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
866: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
867: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
874: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
875: Dim previous As Double=BodyVolume(doc)
876: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
877: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
879: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
880: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
881: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
882: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
887: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
888: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
889: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
890: Dim radius As Double,straight As Double,hemType As Integer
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
902: Throw New Exception("Unknown hem type " & kind)
        End Select
904: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
905: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
906: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
907: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
908: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
909: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
910: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
911: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
912: Return feature
    End Function

    Private Sub SetFlangeVariable(ByVal doc As Object, ByVal suffix As String, ByVal value As Double)
916: Dim variables As Object=doc.Variables.Query("*"),matches As New List(Of Object)()
        For i As Integer=1 To CInt(variables.Count)
918: Dim variable As Object=variables.Item(i)
919: If CStr(doc.Variables.GetName(variable)).EndsWith(suffix,StringComparison.OrdinalIgnoreCase) Then matches.Add(variable)
        Next
921: If matches.Count<>1 Then Throw New Exception("Flange parameter " & suffix & " expected one match; measured " & matches.Count)
922: Dim selected As Object=matches(0)
        selected.Value=value
924: If Math.Abs(CDbl(selected.Value)-value)>0.000000001 Then Throw New Exception("Flange parameter " & suffix & " did not retain " & value)
    End Sub
    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
927: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
929: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
931: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
933: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
935: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
936: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange dimensions"
940: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
941: Dim span As Double=high(0)-low(0)
942: If width>=0 Then SetFlangeVariable(doc,"_FlangeWidth",width)
        SetFlangeVariable(doc,"_FlangeOffset1",firstOffset)
944: If secondOffset>=0 Then SetFlangeVariable(doc,"_FlangeOffset2",secondOffset)
945: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
946: Dim actual() As Double=UpperFlangeBounds(model)
947: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then
            ' The kernel may reference the opposite end of the selected edge.
            SetFlangeVariable(doc,"_FlangeOffset1",If(width>=0,span-firstOffset-width,secondOffset))
950: If width<0 Then SetFlangeVariable(doc,"_FlangeOffset2",firstOffset)
            actual=UpperFlangeBounds(model)
        End If
953: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' Installed 2026 CE raises an intermittent E_FAIL when a good feature's Status is read right after an edit
        ' (S02f and S02g each failed there on different runs although the bounds and volume were right). Use the
        ' Status when it can be read; otherwise the exact bounds above and the volume acceptance are the gate.
957: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.Flanges.Item(model.Flanges.Count).Status)
                Exit For
            Catch ex As Exception
963: If ex.HResult <> -2147467259 Then Throw
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
968: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
972: Dim flat As Object=doc.FlatPatternModels.Add(model)
973: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
974: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
975: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
977: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
978: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
979: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
981: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
983: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
988: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
989: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
990: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
991: Dim lines(3) As Object
        For i As Integer=0 To 3
993: Dim j As Integer=(i+1) Mod 4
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
1005: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
1008: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
1009: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
1010: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
1012: Dim variables As Object=doc.Variables.Query("*")
1013: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
1015: Dim candidate As Object=variables.Item(i)
            Try
1017: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
1018: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
1019: candidate.Formula=expression
1020: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
1027: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
1028: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
1029: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
1033: If relief<>"default" Then
1034: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
1037: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
1039: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
1044: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
1046: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
1050: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
1052: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
1057: Dim parent As String = ""
1058: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
1064: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
1065: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
1069: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1076: Dim assigned As Object
1077: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1084: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1086: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1091: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1092: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1093: Return filename
        Catch ex As Exception
1095: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1103: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1106: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1114: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1118: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1120: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1124: Dim sets As Object = doc.Properties
1125: Dim summary As Object = doc.SummaryInfo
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
1140: If prop Is Nothing Then Continue For
                Try
1142: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1143: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
1155: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
1156: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
1157: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
1158: Dim vertices As New SortedSet(Of String)()
        For i As Integer = 1 To CInt(doc.Models.Count)
1160: Dim body As Object = doc.Models.Item(i).Body
1161: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            volume += ExactVolume(body) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
1168: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
1177: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
1179: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
1181: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
1185: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
1189: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
1191: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
1196: If CInt(doc.FlatPatternModels.Count)>0 Then
1197: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
1199: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
1205: Dim baseId As String=Nothing
1206: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
1207: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
1208: If baseId Is Nothing Then Return
1209: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
1213: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
1214: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
1217: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
1220: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
1221: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
1225: If expected Is Nothing Then Return
1226: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
1227: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
1231: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
1232: If Not Directory.Exists(root) Then Return Nothing
1233: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
1236: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
1238: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
1242: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
1243: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
1245: Dim doc As Object = Nothing
1246: Dim misses As New List(Of String)()
1247: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
1249: stepName = "readback/open " & kind
1250: Dim target As String = Path.Combine(RunFolder, id & suffix)
1251: If suffix = ".step" Then
1252: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
1253: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
1257: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
1259: doc = app.Documents.Open(target)
                End If
1261: stepName = "readback/measure " & kind
1262: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
1265: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
1266: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
1269: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
1271: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
1272: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
1277: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
1281: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
1283: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
1288: Dim misses As New List(Of String)()
1289: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
1290: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
1297: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
1303: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
1305: If expected.ContainsKey("solidworks_sheet") Then
1306: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
1310: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
1314: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
1315: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
1323: Return misses
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
1327: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
1328: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
1329: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
1331: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
1335: Dim version As String = CStr(app.Version)
1336: Dim parts As String() = version.Split("."c)
1337: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
1338: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
1340: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
1341: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
1344: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
1351: Dim id As String = CStr(design("id"))
                currentRecipe=id
1353: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
1354: Dim nativeSuffix As String = CStr(design("suffix"))
1355: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
1356: Dim doc As Object = Nothing
                Try
1358: If CBool(design("scripted")) Then
1359: stepName = "Documents.Add"
1360: doc = app.Documents.Add(CStr(design("progid")))
1361: stepName = "ModelingMode"
1362: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
1363: stepName = "runtime interop"
                        InitializeInterop(app)
1365: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
1367: BlankProperties(doc)
1368: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
1370: BuildDesign(doc, id)
1371: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
1372: stepName = "measure/expect"
1373: If nativeSuffix <> ".asm" Then
1374: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
1375: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
1377: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
1380: If misses.Count > 0 Then
                                row("status") = "fail"
1382: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
1385: stepName = "privacy/native"
1386: BlankProperties(doc)
1387: stepName = "SaveAs/native"
1388: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
1389: stepName = "privacy/STEP"
1390: BlankProperties(doc)
1391: stepName = "SaveAs/STEP"
1392: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
1394: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
1395: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
1400: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
1404: Dim location As Integer = Erl()
1405: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1406: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
1408: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail","failed")
1409: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = errorText
                Finally
1412: If doc IsNot Nothing Then
                        Try
1414: stepName = "Close"
1415: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
1417: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
1423: If CStr(row("status")) = "ok" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
1427: Dim location As Integer = Erl()
1428: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1429: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
1435: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
1441: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
1463: Dim arc10, arc6, arc8, axial18, axis12, axisline11, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, diagnostic14, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension19, dimension20, dimension21, dimension22, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge26, edge27, edge28, edge29, edge7, face10, face12, face13, face14, face15, face16, face17, face19, face20, face23, face7, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature22, feature24, feature8, feature9, filename1, filename4, flange14, flange15, ground3, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line4, line5, line6, line7, line8, line9, mirror27, mirror28, mirror33, model, occurrence2, occurrence5, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane18, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile20, profile22, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps19, ps2, ps21, ps3, ps6, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, round17, round30, span13, thinwall13, validation10, validation12, validation14, validation16, validation17, validation18, validation21, validation22, validation23, validation24, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume20, volume21, volume23, volume24, volume25, volume27, volume28, volume29, volume31, volume34, volume7, volume8, volume9 As Object
1464: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array17, array18, array19, array2, array20, array21, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
1470: stepName = "helpers.BasePlane"
1471: plane1 = BasePlane(doc, "XY")
1472: stepName = "doc.ProfileSets.Add"
1473: ps2 = doc.ProfileSets.Add()
1474: stepName = "ps2.Profiles.Add"
1475: profile3 = ps2.Profiles.Add(plane1)
1476: stepName = "profile3.Lines2d.AddBy2Points"
1477: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1478: stepName = "profile3.Lines2d.AddBy2Points"
1479: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1480: stepName = "profile3.Lines2d.AddBy2Points"
1481: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1482: stepName = "profile3.Lines2d.AddBy2Points"
1483: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1484: stepName = "profile3.Relations2d.AddKeypoint"
1485: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1486: stepName = "profile3.Relations2d.AddKeypoint"
1487: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1488: stepName = "profile3.Relations2d.AddKeypoint"
1489: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1490: stepName = "profile3.Relations2d.AddKeypoint"
1491: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1492: stepName = "profile3.Relations2d.AddFix"
1493: profile3.Relations2d.AddFix(line4)
1494: stepName = "profile3.Relations2d.AddFix"
1495: profile3.Relations2d.AddFix(line6)
1496: stepName = "profile3.Dimensions.Constraint"
1497: profile3.Dimensions.Constraint = False
1498: stepName = "profile3.Dimensions.AddLength"
1499: dimension8 = profile3.Dimensions.AddLength(line4)
1500: stepName = "profile3.Dimensions.AddLength"
1501: dimension9 = profile3.Dimensions.AddLength(line5)
1502: stepName = "profile3.End"
1503: validation10 = profile3.[End](12)
1504: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1505: stepName = "profile3.Visible"
1506: profile3.Visible = False
1507: stepName = "helpers.BodyVolume"
1508: volume11 = BodyVolume(doc)
1509: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1510: array1 = TypedArray("Profile", New Object() {profile3})
1511: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
1512: stepName = "helpers.CheckFeature"
1513: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1514: stepName = "model.ExtrudedProtrusions.Item"
1515: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
1517: stepName = "helpers.BasePlane"
1518: plane1 = BasePlane(doc, "XY")
1519: stepName = "doc.ProfileSets.Add"
1520: ps2 = doc.ProfileSets.Add()
1521: stepName = "ps2.Profiles.Add"
1522: profile3 = ps2.Profiles.Add(plane1)
1523: stepName = "profile3.Lines2d.AddBy2Points"
1524: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1525: stepName = "profile3.Lines2d.AddBy2Points"
1526: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1527: stepName = "profile3.Lines2d.AddBy2Points"
1528: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1529: stepName = "profile3.Lines2d.AddBy2Points"
1530: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1531: stepName = "profile3.Relations2d.AddKeypoint"
1532: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1533: stepName = "profile3.Relations2d.AddKeypoint"
1534: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1535: stepName = "profile3.Relations2d.AddKeypoint"
1536: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1537: stepName = "profile3.Relations2d.AddKeypoint"
1538: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1539: stepName = "profile3.Relations2d.AddFix"
1540: profile3.Relations2d.AddFix(line4)
1541: stepName = "profile3.Relations2d.AddFix"
1542: profile3.Relations2d.AddFix(line6)
1543: stepName = "profile3.Dimensions.Constraint"
1544: profile3.Dimensions.Constraint = False
1545: stepName = "profile3.Dimensions.AddLength"
1546: dimension8 = profile3.Dimensions.AddLength(line4)
1547: stepName = "profile3.Dimensions.AddLength"
1548: dimension9 = profile3.Dimensions.AddLength(line5)
1549: stepName = "profile3.End"
1550: validation10 = profile3.[End](12)
1551: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1552: stepName = "profile3.Visible"
1553: profile3.Visible = False
1554: stepName = "helpers.BodyVolume"
1555: volume11 = BodyVolume(doc)
1556: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1557: array2 = TypedArray("Profile", New Object() {profile3})
1558: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
1559: stepName = "helpers.CheckFeature"
1560: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1561: stepName = "model.ExtrudedProtrusions.Item"
1562: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
1564: stepName = "helpers.BasePlane"
1565: plane1 = BasePlane(doc, "XZ")
1566: stepName = "doc.ProfileSets.Add"
1567: ps2 = doc.ProfileSets.Add()
1568: stepName = "ps2.Profiles.Add"
1569: profile3 = ps2.Profiles.Add(plane1)
1570: stepName = "profile3.Lines2d.AddBy2Points"
1571: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1572: stepName = "profile3.Lines2d.AddBy2Points"
1573: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1574: stepName = "profile3.Lines2d.AddBy2Points"
1575: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1576: stepName = "profile3.Lines2d.AddBy2Points"
1577: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
1578: stepName = "profile3.Relations2d.AddKeypoint"
1579: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1580: stepName = "profile3.Relations2d.AddKeypoint"
1581: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1582: stepName = "profile3.Relations2d.AddKeypoint"
1583: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1584: stepName = "profile3.Relations2d.AddKeypoint"
1585: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1586: stepName = "profile3.Relations2d.AddFix"
1587: profile3.Relations2d.AddFix(line4)
1588: stepName = "profile3.Relations2d.AddFix"
1589: profile3.Relations2d.AddFix(line6)
1590: stepName = "profile3.Dimensions.Constraint"
1591: profile3.Dimensions.Constraint = False
1592: stepName = "profile3.Dimensions.AddLength"
1593: dimension8 = profile3.Dimensions.AddLength(line4)
1594: stepName = "profile3.Dimensions.AddLength"
1595: dimension9 = profile3.Dimensions.AddLength(line5)
1596: stepName = "profile3.End"
1597: validation10 = profile3.[End](12)
1598: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1599: stepName = "profile3.Visible"
1600: profile3.Visible = False
1601: stepName = "profile3.Lines2d.AddBy2Points"
1602: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1603: stepName = "profile3.SetAxisOfRevolution"
1604: axis12 = profile3.SetAxisOfRevolution(axisline11)
1605: stepName = "helpers.BodyVolume"
1606: volume13 = BodyVolume(doc)
1607: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1608: array3 = TypedArray("Profile", New Object() {profile3})
1609: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
1610: stepName = "helpers.CheckFeature"
1611: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1612: stepName = "model.RevolvedProtrusions.Item"
1613: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
1615: stepName = "helpers.BasePlane"
1616: plane1 = BasePlane(doc, "XZ")
1617: stepName = "doc.ProfileSets.Add"
1618: ps2 = doc.ProfileSets.Add()
1619: stepName = "ps2.Profiles.Add"
1620: profile3 = ps2.Profiles.Add(plane1)
1621: stepName = "profile3.Lines2d.AddBy2Points"
1622: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1623: stepName = "profile3.Lines2d.AddBy2Points"
1624: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1625: stepName = "profile3.Lines2d.AddBy2Points"
1626: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1627: stepName = "profile3.Lines2d.AddBy2Points"
1628: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
1629: stepName = "profile3.Relations2d.AddKeypoint"
1630: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1631: stepName = "profile3.Relations2d.AddKeypoint"
1632: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1633: stepName = "profile3.Relations2d.AddKeypoint"
1634: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1635: stepName = "profile3.Relations2d.AddKeypoint"
1636: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1637: stepName = "profile3.Relations2d.AddFix"
1638: profile3.Relations2d.AddFix(line4)
1639: stepName = "profile3.Relations2d.AddFix"
1640: profile3.Relations2d.AddFix(line6)
1641: stepName = "profile3.Dimensions.Constraint"
1642: profile3.Dimensions.Constraint = False
1643: stepName = "profile3.Dimensions.AddLength"
1644: dimension8 = profile3.Dimensions.AddLength(line4)
1645: stepName = "profile3.Dimensions.AddLength"
1646: dimension9 = profile3.Dimensions.AddLength(line5)
1647: stepName = "profile3.End"
1648: validation10 = profile3.[End](12)
1649: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1650: stepName = "profile3.Visible"
1651: profile3.Visible = False
1652: stepName = "profile3.Lines2d.AddBy2Points"
1653: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1654: stepName = "profile3.SetAxisOfRevolution"
1655: axis12 = profile3.SetAxisOfRevolution(axisline11)
1656: stepName = "helpers.BodyVolume"
1657: volume13 = BodyVolume(doc)
1658: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1659: array4 = TypedArray("Profile", New Object() {profile3})
1660: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
1661: stepName = "helpers.CheckFeature"
1662: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1663: stepName = "model.RevolvedProtrusions.Item"
1664: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
1666: stepName = "helpers.BasePlane"
1667: plane1 = BasePlane(doc, "XY")
1668: stepName = "doc.ProfileSets.Add"
1669: ps2 = doc.ProfileSets.Add()
1670: stepName = "ps2.Profiles.Add"
1671: profile3 = ps2.Profiles.Add(plane1)
1672: stepName = "profile3.Lines2d.AddBy2Points"
1673: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1674: stepName = "profile3.Lines2d.AddBy2Points"
1675: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1676: stepName = "profile3.Lines2d.AddBy2Points"
1677: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1678: stepName = "profile3.Lines2d.AddBy2Points"
1679: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1680: stepName = "profile3.Relations2d.AddKeypoint"
1681: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1682: stepName = "profile3.Relations2d.AddKeypoint"
1683: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1684: stepName = "profile3.Relations2d.AddKeypoint"
1685: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1686: stepName = "profile3.Relations2d.AddKeypoint"
1687: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1688: stepName = "profile3.Relations2d.AddFix"
1689: profile3.Relations2d.AddFix(line4)
1690: stepName = "profile3.Relations2d.AddFix"
1691: profile3.Relations2d.AddFix(line6)
1692: stepName = "profile3.Dimensions.Constraint"
1693: profile3.Dimensions.Constraint = False
1694: stepName = "profile3.Dimensions.AddLength"
1695: dimension8 = profile3.Dimensions.AddLength(line4)
1696: stepName = "profile3.Dimensions.AddLength"
1697: dimension9 = profile3.Dimensions.AddLength(line5)
1698: stepName = "profile3.End"
1699: validation10 = profile3.[End](12)
1700: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1701: stepName = "profile3.Visible"
1702: profile3.Visible = False
1703: stepName = "helpers.BodyVolume"
1704: volume11 = BodyVolume(doc)
1705: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1706: array5 = TypedArray("Profile", New Object() {profile3})
1707: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
1708: stepName = "helpers.CheckFeature"
1709: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1710: stepName = "model.ExtrudedProtrusions.Item"
1711: feature12 = model.ExtrudedProtrusions.Item(1)
1712: stepName = "helpers.FaceAt"
1713: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1714: stepName = "doc.RefPlanes.AddParallelByDistance"
1715: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1716: stepName = "doc.ProfileSets.Add"
1717: ps15 = doc.ProfileSets.Add()
1718: stepName = "ps15.Profiles.Add"
1719: profile16 = ps15.Profiles.Add(plane14)
1720: stepName = "profile16.Holes2d.Add"
1721: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1722: stepName = "profile16.End"
1723: validation18 = profile16.[End](1)
1724: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1725: stepName = "profile16.Visible"
1726: profile16.Visible = False
1727: stepName = "doc.HoleDataCollection.Add"
1728: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
1729: stepName = "helpers.BodyVolume"
1730: volume21 = BodyVolume(doc)
1731: stepName = "model.Holes.AddThroughAll"
1732: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1733: stepName = "helpers.CheckFeature"
1734: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
1736: stepName = "helpers.BasePlane"
1737: plane1 = BasePlane(doc, "XY")
1738: stepName = "doc.ProfileSets.Add"
1739: ps2 = doc.ProfileSets.Add()
1740: stepName = "ps2.Profiles.Add"
1741: profile3 = ps2.Profiles.Add(plane1)
1742: stepName = "profile3.Lines2d.AddBy2Points"
1743: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1744: stepName = "profile3.Lines2d.AddBy2Points"
1745: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1746: stepName = "profile3.Lines2d.AddBy2Points"
1747: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1748: stepName = "profile3.Lines2d.AddBy2Points"
1749: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1750: stepName = "profile3.Relations2d.AddKeypoint"
1751: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1752: stepName = "profile3.Relations2d.AddKeypoint"
1753: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1754: stepName = "profile3.Relations2d.AddKeypoint"
1755: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1756: stepName = "profile3.Relations2d.AddKeypoint"
1757: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1758: stepName = "profile3.Relations2d.AddFix"
1759: profile3.Relations2d.AddFix(line4)
1760: stepName = "profile3.Relations2d.AddFix"
1761: profile3.Relations2d.AddFix(line6)
1762: stepName = "profile3.Dimensions.Constraint"
1763: profile3.Dimensions.Constraint = False
1764: stepName = "profile3.Dimensions.AddLength"
1765: dimension8 = profile3.Dimensions.AddLength(line4)
1766: stepName = "profile3.Dimensions.AddLength"
1767: dimension9 = profile3.Dimensions.AddLength(line5)
1768: stepName = "profile3.End"
1769: validation10 = profile3.[End](12)
1770: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1771: stepName = "profile3.Visible"
1772: profile3.Visible = False
1773: stepName = "helpers.BodyVolume"
1774: volume11 = BodyVolume(doc)
1775: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1776: array6 = TypedArray("Profile", New Object() {profile3})
1777: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
1778: stepName = "helpers.CheckFeature"
1779: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1780: stepName = "model.ExtrudedProtrusions.Item"
1781: feature12 = model.ExtrudedProtrusions.Item(1)
1782: stepName = "helpers.FaceAt"
1783: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1784: stepName = "doc.RefPlanes.AddParallelByDistance"
1785: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1786: stepName = "doc.ProfileSets.Add"
1787: ps15 = doc.ProfileSets.Add()
1788: stepName = "ps15.Profiles.Add"
1789: profile16 = ps15.Profiles.Add(plane14)
1790: stepName = "profile16.Holes2d.Add"
1791: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1792: stepName = "profile16.End"
1793: validation18 = profile16.[End](1)
1794: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1795: stepName = "profile16.Visible"
1796: profile16.Visible = False
1797: stepName = "doc.HoleDataCollection.Add"
1798: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
1799: stepName = "helpers.BodyVolume"
1800: volume21 = BodyVolume(doc)
1801: stepName = "model.Holes.AddThroughAll"
1802: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1803: stepName = "helpers.CheckFeature"
1804: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
1806: stepName = "helpers.BasePlane"
1807: plane1 = BasePlane(doc, "XY")
1808: stepName = "doc.ProfileSets.Add"
1809: ps2 = doc.ProfileSets.Add()
1810: stepName = "ps2.Profiles.Add"
1811: profile3 = ps2.Profiles.Add(plane1)
1812: stepName = "profile3.Lines2d.AddBy2Points"
1813: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1814: stepName = "profile3.Lines2d.AddBy2Points"
1815: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1816: stepName = "profile3.Lines2d.AddBy2Points"
1817: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1818: stepName = "profile3.Lines2d.AddBy2Points"
1819: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1820: stepName = "profile3.Relations2d.AddKeypoint"
1821: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1822: stepName = "profile3.Relations2d.AddKeypoint"
1823: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1824: stepName = "profile3.Relations2d.AddKeypoint"
1825: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1826: stepName = "profile3.Relations2d.AddKeypoint"
1827: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1828: stepName = "profile3.Relations2d.AddFix"
1829: profile3.Relations2d.AddFix(line4)
1830: stepName = "profile3.Relations2d.AddFix"
1831: profile3.Relations2d.AddFix(line6)
1832: stepName = "profile3.Dimensions.Constraint"
1833: profile3.Dimensions.Constraint = False
1834: stepName = "profile3.Dimensions.AddLength"
1835: dimension8 = profile3.Dimensions.AddLength(line4)
1836: stepName = "profile3.Dimensions.AddLength"
1837: dimension9 = profile3.Dimensions.AddLength(line5)
1838: stepName = "profile3.End"
1839: validation10 = profile3.[End](12)
1840: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1841: stepName = "profile3.Visible"
1842: profile3.Visible = False
1843: stepName = "helpers.BodyVolume"
1844: volume11 = BodyVolume(doc)
1845: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1846: array7 = TypedArray("Profile", New Object() {profile3})
1847: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
1848: stepName = "helpers.CheckFeature"
1849: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1850: stepName = "model.ExtrudedProtrusions.Item"
1851: feature12 = model.ExtrudedProtrusions.Item(1)
1852: stepName = "helpers.EdgeAt"
1853: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1854: stepName = "helpers.BodyVolume"
1855: volume15 = BodyVolume(doc)
1856: stepName = "model.Rounds.Add"
1857: array8 = TypedArray("Edge", New Object() {edge13})
1858: array9 = TypedArray("Double", New Object() {0.002})
1859: round14 = model.Rounds.Add(1, array8, array9)
1860: stepName = "helpers.CheckFeature"
1861: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
1863: stepName = "helpers.BasePlane"
1864: plane1 = BasePlane(doc, "XY")
1865: stepName = "doc.ProfileSets.Add"
1866: ps2 = doc.ProfileSets.Add()
1867: stepName = "ps2.Profiles.Add"
1868: profile3 = ps2.Profiles.Add(plane1)
1869: stepName = "profile3.Lines2d.AddBy2Points"
1870: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1871: stepName = "profile3.Lines2d.AddBy2Points"
1872: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1873: stepName = "profile3.Lines2d.AddBy2Points"
1874: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1875: stepName = "profile3.Lines2d.AddBy2Points"
1876: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1877: stepName = "profile3.Relations2d.AddKeypoint"
1878: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1879: stepName = "profile3.Relations2d.AddKeypoint"
1880: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1881: stepName = "profile3.Relations2d.AddKeypoint"
1882: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1883: stepName = "profile3.Relations2d.AddKeypoint"
1884: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1885: stepName = "profile3.Relations2d.AddFix"
1886: profile3.Relations2d.AddFix(line4)
1887: stepName = "profile3.Relations2d.AddFix"
1888: profile3.Relations2d.AddFix(line6)
1889: stepName = "profile3.Dimensions.Constraint"
1890: profile3.Dimensions.Constraint = False
1891: stepName = "profile3.Dimensions.AddLength"
1892: dimension8 = profile3.Dimensions.AddLength(line4)
1893: stepName = "profile3.Dimensions.AddLength"
1894: dimension9 = profile3.Dimensions.AddLength(line5)
1895: stepName = "profile3.End"
1896: validation10 = profile3.[End](12)
1897: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1898: stepName = "profile3.Visible"
1899: profile3.Visible = False
1900: stepName = "helpers.BodyVolume"
1901: volume11 = BodyVolume(doc)
1902: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1903: array10 = TypedArray("Profile", New Object() {profile3})
1904: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
1905: stepName = "helpers.CheckFeature"
1906: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1907: stepName = "model.ExtrudedProtrusions.Item"
1908: feature12 = model.ExtrudedProtrusions.Item(1)
1909: stepName = "helpers.EdgeAt"
1910: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1911: stepName = "helpers.BodyVolume"
1912: volume15 = BodyVolume(doc)
1913: stepName = "model.Rounds.Add"
1914: array11 = TypedArray("Edge", New Object() {edge13})
1915: array12 = TypedArray("Double", New Object() {0.003})
1916: round14 = model.Rounds.Add(1, array11, array12)
1917: stepName = "helpers.CheckFeature"
1918: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
1920: stepName = "helpers.BasePlane"
1921: plane1 = BasePlane(doc, "XY")
1922: stepName = "doc.ProfileSets.Add"
1923: ps2 = doc.ProfileSets.Add()
1924: stepName = "ps2.Profiles.Add"
1925: profile3 = ps2.Profiles.Add(plane1)
1926: stepName = "profile3.Lines2d.AddBy2Points"
1927: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1928: stepName = "profile3.Lines2d.AddBy2Points"
1929: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1930: stepName = "profile3.Lines2d.AddBy2Points"
1931: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1932: stepName = "profile3.Lines2d.AddBy2Points"
1933: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1934: stepName = "profile3.Relations2d.AddKeypoint"
1935: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1936: stepName = "profile3.Relations2d.AddKeypoint"
1937: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1938: stepName = "profile3.Relations2d.AddKeypoint"
1939: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1940: stepName = "profile3.Relations2d.AddKeypoint"
1941: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1942: stepName = "profile3.Relations2d.AddFix"
1943: profile3.Relations2d.AddFix(line4)
1944: stepName = "profile3.Relations2d.AddFix"
1945: profile3.Relations2d.AddFix(line6)
1946: stepName = "profile3.Dimensions.Constraint"
1947: profile3.Dimensions.Constraint = False
1948: stepName = "profile3.Dimensions.AddLength"
1949: dimension8 = profile3.Dimensions.AddLength(line4)
1950: stepName = "profile3.Dimensions.AddLength"
1951: dimension9 = profile3.Dimensions.AddLength(line5)
1952: stepName = "profile3.End"
1953: validation10 = profile3.[End](12)
1954: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1955: stepName = "profile3.Visible"
1956: profile3.Visible = False
1957: stepName = "helpers.BodyVolume"
1958: volume11 = BodyVolume(doc)
1959: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1960: array13 = TypedArray("Profile", New Object() {profile3})
1961: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
1962: stepName = "helpers.CheckFeature"
1963: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1964: stepName = "model.ExtrudedProtrusions.Item"
1965: feature12 = model.ExtrudedProtrusions.Item(1)
1966: stepName = "helpers.EdgeAt"
1967: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1968: stepName = "helpers.EdgeAt"
1969: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
1970: stepName = "helpers.BodyVolume"
1971: volume16 = BodyVolume(doc)
1972: stepName = "model.Rounds.Add"
1973: array14 = TypedArray("Edge", New Object() {edge13, edge14})
1974: array15 = TypedArray("Double", New Object() {0.002, 0.002})
1975: round15 = model.Rounds.Add(2, array14, array15)
1976: stepName = "helpers.CheckFeature"
1977: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
1979: stepName = "helpers.BasePlane"
1980: plane1 = BasePlane(doc, "XY")
1981: stepName = "doc.ProfileSets.Add"
1982: ps2 = doc.ProfileSets.Add()
1983: stepName = "ps2.Profiles.Add"
1984: profile3 = ps2.Profiles.Add(plane1)
1985: stepName = "profile3.Lines2d.AddBy2Points"
1986: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1987: stepName = "profile3.Lines2d.AddBy2Points"
1988: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1989: stepName = "profile3.Lines2d.AddBy2Points"
1990: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1991: stepName = "profile3.Lines2d.AddBy2Points"
1992: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1993: stepName = "profile3.Relations2d.AddKeypoint"
1994: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1995: stepName = "profile3.Relations2d.AddKeypoint"
1996: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1997: stepName = "profile3.Relations2d.AddKeypoint"
1998: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1999: stepName = "profile3.Relations2d.AddKeypoint"
2000: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2001: stepName = "profile3.Relations2d.AddFix"
2002: profile3.Relations2d.AddFix(line4)
2003: stepName = "profile3.Relations2d.AddFix"
2004: profile3.Relations2d.AddFix(line6)
2005: stepName = "profile3.Dimensions.Constraint"
2006: profile3.Dimensions.Constraint = False
2007: stepName = "profile3.Dimensions.AddLength"
2008: dimension8 = profile3.Dimensions.AddLength(line4)
2009: stepName = "profile3.Dimensions.AddLength"
2010: dimension9 = profile3.Dimensions.AddLength(line5)
2011: stepName = "profile3.End"
2012: validation10 = profile3.[End](12)
2013: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2014: stepName = "profile3.Visible"
2015: profile3.Visible = False
2016: stepName = "helpers.BodyVolume"
2017: volume11 = BodyVolume(doc)
2018: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2019: array16 = TypedArray("Profile", New Object() {profile3})
2020: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
2021: stepName = "helpers.CheckFeature"
2022: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2023: stepName = "model.ExtrudedProtrusions.Item"
2024: feature12 = model.ExtrudedProtrusions.Item(1)
2025: stepName = "helpers.EdgeAt"
2026: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2027: stepName = "helpers.VertexAt"
2028: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2029: stepName = "helpers.VertexAt"
2030: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2031: stepName = "helpers.BodyVolume"
2032: volume17 = BodyVolume(doc)
2033: stepName = "model.Rounds.AddVariable"
2034: array17 = TypedArray("Edge", New Object() {edge13})
2035: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2036: array19 = TypedArray("Double", New Object() {0.001, 0.003})
2037: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
2038: stepName = "helpers.CheckFeature"
2039: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
2041: stepName = "helpers.BasePlane"
2042: plane1 = BasePlane(doc, "XY")
2043: stepName = "doc.ProfileSets.Add"
2044: ps2 = doc.ProfileSets.Add()
2045: stepName = "ps2.Profiles.Add"
2046: profile3 = ps2.Profiles.Add(plane1)
2047: stepName = "profile3.Lines2d.AddBy2Points"
2048: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2049: stepName = "profile3.Lines2d.AddBy2Points"
2050: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2051: stepName = "profile3.Lines2d.AddBy2Points"
2052: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2053: stepName = "profile3.Lines2d.AddBy2Points"
2054: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2055: stepName = "profile3.Relations2d.AddKeypoint"
2056: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2057: stepName = "profile3.Relations2d.AddKeypoint"
2058: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2059: stepName = "profile3.Relations2d.AddKeypoint"
2060: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2061: stepName = "profile3.Relations2d.AddKeypoint"
2062: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2063: stepName = "profile3.Relations2d.AddFix"
2064: profile3.Relations2d.AddFix(line4)
2065: stepName = "profile3.Relations2d.AddFix"
2066: profile3.Relations2d.AddFix(line6)
2067: stepName = "profile3.Dimensions.Constraint"
2068: profile3.Dimensions.Constraint = False
2069: stepName = "profile3.Dimensions.AddLength"
2070: dimension8 = profile3.Dimensions.AddLength(line4)
2071: stepName = "profile3.Dimensions.AddLength"
2072: dimension9 = profile3.Dimensions.AddLength(line5)
2073: stepName = "profile3.End"
2074: validation10 = profile3.[End](12)
2075: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2076: stepName = "profile3.Visible"
2077: profile3.Visible = False
2078: stepName = "helpers.BodyVolume"
2079: volume11 = BodyVolume(doc)
2080: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2081: array20 = TypedArray("Profile", New Object() {profile3})
2082: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
2083: stepName = "helpers.CheckFeature"
2084: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2085: stepName = "model.ExtrudedProtrusions.Item"
2086: feature12 = model.ExtrudedProtrusions.Item(1)
2087: stepName = "helpers.EdgeAt"
2088: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2089: stepName = "helpers.VertexAt"
2090: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2091: stepName = "helpers.VertexAt"
2092: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2093: stepName = "helpers.BodyVolume"
2094: volume17 = BodyVolume(doc)
2095: stepName = "model.Rounds.AddVariable"
2096: array21 = TypedArray("Edge", New Object() {edge13})
2097: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2098: array23 = TypedArray("Double", New Object() {0.003, 0.001})
2099: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
2100: stepName = "helpers.CheckFeature"
2101: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
2103: stepName = "helpers.BasePlane"
2104: plane1 = BasePlane(doc, "XY")
2105: stepName = "doc.ProfileSets.Add"
2106: ps2 = doc.ProfileSets.Add()
2107: stepName = "ps2.Profiles.Add"
2108: profile3 = ps2.Profiles.Add(plane1)
2109: stepName = "profile3.Lines2d.AddBy2Points"
2110: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2111: stepName = "profile3.Lines2d.AddBy2Points"
2112: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2113: stepName = "profile3.Lines2d.AddBy2Points"
2114: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2115: stepName = "profile3.Lines2d.AddBy2Points"
2116: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2117: stepName = "profile3.Relations2d.AddKeypoint"
2118: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2119: stepName = "profile3.Relations2d.AddKeypoint"
2120: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2121: stepName = "profile3.Relations2d.AddKeypoint"
2122: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2123: stepName = "profile3.Relations2d.AddKeypoint"
2124: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2125: stepName = "profile3.Relations2d.AddFix"
2126: profile3.Relations2d.AddFix(line4)
2127: stepName = "profile3.Relations2d.AddFix"
2128: profile3.Relations2d.AddFix(line6)
2129: stepName = "profile3.Dimensions.Constraint"
2130: profile3.Dimensions.Constraint = False
2131: stepName = "profile3.Dimensions.AddLength"
2132: dimension8 = profile3.Dimensions.AddLength(line4)
2133: stepName = "profile3.Dimensions.AddLength"
2134: dimension9 = profile3.Dimensions.AddLength(line5)
2135: stepName = "profile3.End"
2136: validation10 = profile3.[End](12)
2137: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2138: stepName = "profile3.Visible"
2139: profile3.Visible = False
2140: stepName = "helpers.BodyVolume"
2141: volume11 = BodyVolume(doc)
2142: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2143: array24 = TypedArray("Profile", New Object() {profile3})
2144: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
2145: stepName = "helpers.CheckFeature"
2146: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2147: stepName = "model.ExtrudedProtrusions.Item"
2148: feature12 = model.ExtrudedProtrusions.Item(1)
2149: stepName = "helpers.EdgeAt"
2150: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2151: stepName = "helpers.BodyVolume"
2152: volume15 = BodyVolume(doc)
2153: stepName = "model.Chamfers.AddEqualSetback"
2154: array25 = TypedArray("Edge", New Object() {edge13})
2155: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
2156: stepName = "helpers.CheckFeature"
2157: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
2159: stepName = "helpers.BasePlane"
2160: plane1 = BasePlane(doc, "XY")
2161: stepName = "doc.ProfileSets.Add"
2162: ps2 = doc.ProfileSets.Add()
2163: stepName = "ps2.Profiles.Add"
2164: profile3 = ps2.Profiles.Add(plane1)
2165: stepName = "profile3.Lines2d.AddBy2Points"
2166: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2167: stepName = "profile3.Lines2d.AddBy2Points"
2168: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2169: stepName = "profile3.Lines2d.AddBy2Points"
2170: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2171: stepName = "profile3.Lines2d.AddBy2Points"
2172: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2173: stepName = "profile3.Relations2d.AddKeypoint"
2174: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2175: stepName = "profile3.Relations2d.AddKeypoint"
2176: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2177: stepName = "profile3.Relations2d.AddKeypoint"
2178: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2179: stepName = "profile3.Relations2d.AddKeypoint"
2180: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2181: stepName = "profile3.Relations2d.AddFix"
2182: profile3.Relations2d.AddFix(line4)
2183: stepName = "profile3.Relations2d.AddFix"
2184: profile3.Relations2d.AddFix(line6)
2185: stepName = "profile3.Dimensions.Constraint"
2186: profile3.Dimensions.Constraint = False
2187: stepName = "profile3.Dimensions.AddLength"
2188: dimension8 = profile3.Dimensions.AddLength(line4)
2189: stepName = "profile3.Dimensions.AddLength"
2190: dimension9 = profile3.Dimensions.AddLength(line5)
2191: stepName = "profile3.End"
2192: validation10 = profile3.[End](12)
2193: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2194: stepName = "profile3.Visible"
2195: profile3.Visible = False
2196: stepName = "helpers.BodyVolume"
2197: volume11 = BodyVolume(doc)
2198: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2199: array26 = TypedArray("Profile", New Object() {profile3})
2200: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
2201: stepName = "helpers.CheckFeature"
2202: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2203: stepName = "model.ExtrudedProtrusions.Item"
2204: feature12 = model.ExtrudedProtrusions.Item(1)
2205: stepName = "helpers.EdgeAt"
2206: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2207: stepName = "helpers.BodyVolume"
2208: volume15 = BodyVolume(doc)
2209: stepName = "model.Chamfers.AddEqualSetback"
2210: array27 = TypedArray("Edge", New Object() {edge13})
2211: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
2212: stepName = "helpers.CheckFeature"
2213: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
2215: stepName = "helpers.BasePlane"
2216: plane1 = BasePlane(doc, "XY")
2217: stepName = "doc.ProfileSets.Add"
2218: ps2 = doc.ProfileSets.Add()
2219: stepName = "ps2.Profiles.Add"
2220: profile3 = ps2.Profiles.Add(plane1)
2221: stepName = "profile3.Lines2d.AddBy2Points"
2222: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2223: stepName = "profile3.Lines2d.AddBy2Points"
2224: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2225: stepName = "profile3.Lines2d.AddBy2Points"
2226: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2227: stepName = "profile3.Lines2d.AddBy2Points"
2228: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2229: stepName = "profile3.Relations2d.AddKeypoint"
2230: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2231: stepName = "profile3.Relations2d.AddKeypoint"
2232: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2233: stepName = "profile3.Relations2d.AddKeypoint"
2234: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2235: stepName = "profile3.Relations2d.AddKeypoint"
2236: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2237: stepName = "profile3.Relations2d.AddFix"
2238: profile3.Relations2d.AddFix(line4)
2239: stepName = "profile3.Relations2d.AddFix"
2240: profile3.Relations2d.AddFix(line6)
2241: stepName = "profile3.Dimensions.Constraint"
2242: profile3.Dimensions.Constraint = False
2243: stepName = "profile3.Dimensions.AddLength"
2244: dimension8 = profile3.Dimensions.AddLength(line4)
2245: stepName = "profile3.Dimensions.AddLength"
2246: dimension9 = profile3.Dimensions.AddLength(line5)
2247: stepName = "profile3.End"
2248: validation10 = profile3.[End](12)
2249: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2250: stepName = "profile3.Visible"
2251: profile3.Visible = False
2252: stepName = "helpers.BodyVolume"
2253: volume11 = BodyVolume(doc)
2254: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2255: array28 = TypedArray("Profile", New Object() {profile3})
2256: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
2257: stepName = "helpers.CheckFeature"
2258: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2259: stepName = "model.ExtrudedProtrusions.Item"
2260: feature12 = model.ExtrudedProtrusions.Item(1)
2261: stepName = "helpers.EdgeAt"
2262: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2263: stepName = "helpers.ChamferFace"
2264: face14 = ChamferFace(model, edge13, False)
2265: stepName = "helpers.BodyVolume"
2266: volume16 = BodyVolume(doc)
2267: stepName = "model.Chamfers.AddUnequalSetback"
2268: array29 = TypedArray("Edge", New Object() {edge13})
2269: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
2270: stepName = "helpers.CheckFeature"
2271: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
2273: stepName = "helpers.BasePlane"
2274: plane1 = BasePlane(doc, "XY")
2275: stepName = "doc.ProfileSets.Add"
2276: ps2 = doc.ProfileSets.Add()
2277: stepName = "ps2.Profiles.Add"
2278: profile3 = ps2.Profiles.Add(plane1)
2279: stepName = "profile3.Lines2d.AddBy2Points"
2280: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2281: stepName = "profile3.Lines2d.AddBy2Points"
2282: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2283: stepName = "profile3.Lines2d.AddBy2Points"
2284: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2285: stepName = "profile3.Lines2d.AddBy2Points"
2286: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2287: stepName = "profile3.Relations2d.AddKeypoint"
2288: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2289: stepName = "profile3.Relations2d.AddKeypoint"
2290: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2291: stepName = "profile3.Relations2d.AddKeypoint"
2292: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2293: stepName = "profile3.Relations2d.AddKeypoint"
2294: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2295: stepName = "profile3.Relations2d.AddFix"
2296: profile3.Relations2d.AddFix(line4)
2297: stepName = "profile3.Relations2d.AddFix"
2298: profile3.Relations2d.AddFix(line6)
2299: stepName = "profile3.Dimensions.Constraint"
2300: profile3.Dimensions.Constraint = False
2301: stepName = "profile3.Dimensions.AddLength"
2302: dimension8 = profile3.Dimensions.AddLength(line4)
2303: stepName = "profile3.Dimensions.AddLength"
2304: dimension9 = profile3.Dimensions.AddLength(line5)
2305: stepName = "profile3.End"
2306: validation10 = profile3.[End](12)
2307: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2308: stepName = "profile3.Visible"
2309: profile3.Visible = False
2310: stepName = "helpers.BodyVolume"
2311: volume11 = BodyVolume(doc)
2312: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2313: array30 = TypedArray("Profile", New Object() {profile3})
2314: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
2315: stepName = "helpers.CheckFeature"
2316: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2317: stepName = "model.ExtrudedProtrusions.Item"
2318: feature12 = model.ExtrudedProtrusions.Item(1)
2319: stepName = "helpers.EdgeAt"
2320: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2321: stepName = "helpers.ChamferFace"
2322: face14 = ChamferFace(model, edge13, True)
2323: stepName = "helpers.BodyVolume"
2324: volume16 = BodyVolume(doc)
2325: stepName = "model.Chamfers.AddUnequalSetback"
2326: array31 = TypedArray("Edge", New Object() {edge13})
2327: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
2328: stepName = "helpers.CheckFeature"
2329: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
2331: stepName = "helpers.BasePlane"
2332: plane1 = BasePlane(doc, "XY")
2333: stepName = "doc.ProfileSets.Add"
2334: ps2 = doc.ProfileSets.Add()
2335: stepName = "ps2.Profiles.Add"
2336: profile3 = ps2.Profiles.Add(plane1)
2337: stepName = "profile3.Lines2d.AddBy2Points"
2338: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2339: stepName = "profile3.Lines2d.AddBy2Points"
2340: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2341: stepName = "profile3.Lines2d.AddBy2Points"
2342: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2343: stepName = "profile3.Lines2d.AddBy2Points"
2344: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2345: stepName = "profile3.Relations2d.AddKeypoint"
2346: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2347: stepName = "profile3.Relations2d.AddKeypoint"
2348: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2349: stepName = "profile3.Relations2d.AddKeypoint"
2350: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2351: stepName = "profile3.Relations2d.AddKeypoint"
2352: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2353: stepName = "profile3.Relations2d.AddFix"
2354: profile3.Relations2d.AddFix(line4)
2355: stepName = "profile3.Relations2d.AddFix"
2356: profile3.Relations2d.AddFix(line6)
2357: stepName = "profile3.Dimensions.Constraint"
2358: profile3.Dimensions.Constraint = False
2359: stepName = "profile3.Dimensions.AddLength"
2360: dimension8 = profile3.Dimensions.AddLength(line4)
2361: stepName = "profile3.Dimensions.AddLength"
2362: dimension9 = profile3.Dimensions.AddLength(line5)
2363: stepName = "profile3.End"
2364: validation10 = profile3.[End](12)
2365: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2366: stepName = "profile3.Visible"
2367: profile3.Visible = False
2368: stepName = "helpers.BodyVolume"
2369: volume11 = BodyVolume(doc)
2370: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2371: array32 = TypedArray("Profile", New Object() {profile3})
2372: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
2373: stepName = "helpers.CheckFeature"
2374: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2375: stepName = "model.ExtrudedProtrusions.Item"
2376: feature12 = model.ExtrudedProtrusions.Item(1)
2377: stepName = "helpers.EdgeAt"
2378: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2379: stepName = "helpers.FaceAt"
2380: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2381: stepName = "helpers.BodyVolume"
2382: volume16 = BodyVolume(doc)
2383: stepName = "model.Chamfers.AddSetbackAngle"
2384: array33 = TypedArray("Edge", New Object() {edge13})
2385: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
2386: stepName = "helpers.CheckFeature"
2387: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
2389: stepName = "helpers.BasePlane"
2390: plane1 = BasePlane(doc, "XY")
2391: stepName = "doc.ProfileSets.Add"
2392: ps2 = doc.ProfileSets.Add()
2393: stepName = "ps2.Profiles.Add"
2394: profile3 = ps2.Profiles.Add(plane1)
2395: stepName = "profile3.Lines2d.AddBy2Points"
2396: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2397: stepName = "profile3.Lines2d.AddBy2Points"
2398: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2399: stepName = "profile3.Lines2d.AddBy2Points"
2400: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2401: stepName = "profile3.Lines2d.AddBy2Points"
2402: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2403: stepName = "profile3.Relations2d.AddKeypoint"
2404: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2405: stepName = "profile3.Relations2d.AddKeypoint"
2406: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2407: stepName = "profile3.Relations2d.AddKeypoint"
2408: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2409: stepName = "profile3.Relations2d.AddKeypoint"
2410: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2411: stepName = "profile3.Relations2d.AddFix"
2412: profile3.Relations2d.AddFix(line4)
2413: stepName = "profile3.Relations2d.AddFix"
2414: profile3.Relations2d.AddFix(line6)
2415: stepName = "profile3.Dimensions.Constraint"
2416: profile3.Dimensions.Constraint = False
2417: stepName = "profile3.Dimensions.AddLength"
2418: dimension8 = profile3.Dimensions.AddLength(line4)
2419: stepName = "profile3.Dimensions.AddLength"
2420: dimension9 = profile3.Dimensions.AddLength(line5)
2421: stepName = "profile3.End"
2422: validation10 = profile3.[End](12)
2423: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2424: stepName = "profile3.Visible"
2425: profile3.Visible = False
2426: stepName = "helpers.BodyVolume"
2427: volume11 = BodyVolume(doc)
2428: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2429: array34 = TypedArray("Profile", New Object() {profile3})
2430: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
2431: stepName = "helpers.CheckFeature"
2432: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2433: stepName = "model.ExtrudedProtrusions.Item"
2434: feature12 = model.ExtrudedProtrusions.Item(1)
2435: stepName = "helpers.EdgeAt"
2436: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2437: stepName = "helpers.FaceAt"
2438: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2439: stepName = "helpers.OtherFace"
2440: face15 = OtherFace(model, edge13, face14)
2441: stepName = "helpers.BodyVolume"
2442: volume17 = BodyVolume(doc)
2443: stepName = "model.Chamfers.AddSetbackAngle"
2444: array35 = TypedArray("Edge", New Object() {edge13})
2445: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
2446: stepName = "helpers.CheckFeature"
2447: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
2449: stepName = "helpers.BasePlane"
2450: plane1 = BasePlane(doc, "XY")
2451: stepName = "doc.ProfileSets.Add"
2452: ps2 = doc.ProfileSets.Add()
2453: stepName = "ps2.Profiles.Add"
2454: profile3 = ps2.Profiles.Add(plane1)
2455: stepName = "profile3.Lines2d.AddBy2Points"
2456: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2457: stepName = "profile3.Lines2d.AddBy2Points"
2458: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2459: stepName = "profile3.Lines2d.AddBy2Points"
2460: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2461: stepName = "profile3.Lines2d.AddBy2Points"
2462: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2463: stepName = "profile3.Relations2d.AddKeypoint"
2464: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2465: stepName = "profile3.Relations2d.AddKeypoint"
2466: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2467: stepName = "profile3.Relations2d.AddKeypoint"
2468: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2469: stepName = "profile3.Relations2d.AddKeypoint"
2470: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2471: stepName = "profile3.Relations2d.AddFix"
2472: profile3.Relations2d.AddFix(line4)
2473: stepName = "profile3.Relations2d.AddFix"
2474: profile3.Relations2d.AddFix(line6)
2475: stepName = "profile3.Dimensions.Constraint"
2476: profile3.Dimensions.Constraint = False
2477: stepName = "profile3.Dimensions.AddLength"
2478: dimension8 = profile3.Dimensions.AddLength(line4)
2479: stepName = "profile3.Dimensions.AddLength"
2480: dimension9 = profile3.Dimensions.AddLength(line5)
2481: stepName = "profile3.End"
2482: validation10 = profile3.[End](12)
2483: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2484: stepName = "profile3.Visible"
2485: profile3.Visible = False
2486: stepName = "helpers.BodyVolume"
2487: volume11 = BodyVolume(doc)
2488: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2489: array36 = TypedArray("Profile", New Object() {profile3})
2490: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
2491: stepName = "helpers.CheckFeature"
2492: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2493: stepName = "model.ExtrudedProtrusions.Item"
2494: feature12 = model.ExtrudedProtrusions.Item(1)
2495: stepName = "helpers.FaceAt"
2496: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2497: stepName = "helpers.BodyVolume"
2498: volume15 = BodyVolume(doc)
2499: stepName = "model.Thinwalls.Add"
2500: array37 = TypedArray("Face", New Object() {face14})
2501: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
2502: stepName = "helpers.CheckFeature"
2503: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
2505: stepName = "helpers.BasePlane"
2506: plane1 = BasePlane(doc, "XY")
2507: stepName = "doc.ProfileSets.Add"
2508: ps2 = doc.ProfileSets.Add()
2509: stepName = "ps2.Profiles.Add"
2510: profile3 = ps2.Profiles.Add(plane1)
2511: stepName = "profile3.Lines2d.AddBy2Points"
2512: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2513: stepName = "profile3.Lines2d.AddBy2Points"
2514: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2515: stepName = "profile3.Lines2d.AddBy2Points"
2516: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2517: stepName = "profile3.Lines2d.AddBy2Points"
2518: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
2538: validation10 = profile3.[End](12)
2539: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2540: stepName = "profile3.Visible"
2541: profile3.Visible = False
2542: stepName = "helpers.BodyVolume"
2543: volume11 = BodyVolume(doc)
2544: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2545: array38 = TypedArray("Profile", New Object() {profile3})
2546: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
2547: stepName = "helpers.CheckFeature"
2548: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2549: stepName = "model.ExtrudedProtrusions.Item"
2550: feature12 = model.ExtrudedProtrusions.Item(1)
2551: stepName = "helpers.FaceAt"
2552: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2553: stepName = "helpers.BodyVolume"
2554: volume15 = BodyVolume(doc)
2555: stepName = "model.Thinwalls.Add"
2556: array39 = TypedArray("Face", New Object() {face14})
2557: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
2558: stepName = "helpers.CheckFeature"
2559: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
2561: stepName = "helpers.BasePlane"
2562: plane1 = BasePlane(doc, "XY")
2563: stepName = "doc.ProfileSets.Add"
2564: ps2 = doc.ProfileSets.Add()
2565: stepName = "ps2.Profiles.Add"
2566: profile3 = ps2.Profiles.Add(plane1)
2567: stepName = "profile3.Lines2d.AddBy2Points"
2568: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2569: stepName = "profile3.Lines2d.AddBy2Points"
2570: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2571: stepName = "profile3.Lines2d.AddBy2Points"
2572: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2573: stepName = "profile3.Lines2d.AddBy2Points"
2574: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2575: stepName = "profile3.Relations2d.AddKeypoint"
2576: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2577: stepName = "profile3.Relations2d.AddKeypoint"
2578: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2579: stepName = "profile3.Relations2d.AddKeypoint"
2580: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2581: stepName = "profile3.Relations2d.AddKeypoint"
2582: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2583: stepName = "profile3.Relations2d.AddFix"
2584: profile3.Relations2d.AddFix(line4)
2585: stepName = "profile3.Relations2d.AddFix"
2586: profile3.Relations2d.AddFix(line6)
2587: stepName = "profile3.Dimensions.Constraint"
2588: profile3.Dimensions.Constraint = False
2589: stepName = "profile3.Dimensions.AddLength"
2590: dimension8 = profile3.Dimensions.AddLength(line4)
2591: stepName = "profile3.Dimensions.AddLength"
2592: dimension9 = profile3.Dimensions.AddLength(line5)
2593: stepName = "profile3.End"
2594: validation10 = profile3.[End](12)
2595: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2596: stepName = "profile3.Visible"
2597: profile3.Visible = False
2598: stepName = "helpers.BodyVolume"
2599: volume11 = BodyVolume(doc)
2600: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2601: array40 = TypedArray("Profile", New Object() {profile3})
2602: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
2603: stepName = "helpers.CheckFeature"
2604: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2605: stepName = "model.ExtrudedProtrusions.Item"
2606: feature12 = model.ExtrudedProtrusions.Item(1)
2607: stepName = "helpers.FaceAt"
2608: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2609: stepName = "doc.RefPlanes.AddParallelByDistance"
2610: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2611: stepName = "doc.ProfileSets.Add"
2612: ps15 = doc.ProfileSets.Add()
2613: stepName = "ps15.Profiles.Add"
2614: profile16 = ps15.Profiles.Add(plane14)
2615: stepName = "profile16.Holes2d.Add"
2616: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2617: stepName = "profile16.End"
2618: validation18 = profile16.[End](1)
2619: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2620: stepName = "profile16.Visible"
2621: profile16.Visible = False
2622: stepName = "doc.HoleDataCollection.Add"
2623: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2624: stepName = "helpers.BodyVolume"
2625: volume21 = BodyVolume(doc)
2626: stepName = "model.Holes.AddThroughAll"
2627: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2628: stepName = "helpers.CheckFeature"
2629: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2630: stepName = "helpers.BasePlane"
2631: plane22 = BasePlane(doc, "XY")
2632: stepName = "helpers.BodyVolume"
2633: volume24 = BodyVolume(doc)
2634: stepName = "model.Patterns.AddByRectangular"
2635: array41 = TypedArray("Hole", New Object() {hole20})
2636: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2637: stepName = "helpers.CheckFeature"
2638: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
2640: stepName = "helpers.BasePlane"
2641: plane1 = BasePlane(doc, "XY")
2642: stepName = "doc.ProfileSets.Add"
2643: ps2 = doc.ProfileSets.Add()
2644: stepName = "ps2.Profiles.Add"
2645: profile3 = ps2.Profiles.Add(plane1)
2646: stepName = "profile3.Lines2d.AddBy2Points"
2647: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2648: stepName = "profile3.Lines2d.AddBy2Points"
2649: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2650: stepName = "profile3.Lines2d.AddBy2Points"
2651: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2652: stepName = "profile3.Lines2d.AddBy2Points"
2653: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2654: stepName = "profile3.Relations2d.AddKeypoint"
2655: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2656: stepName = "profile3.Relations2d.AddKeypoint"
2657: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2658: stepName = "profile3.Relations2d.AddKeypoint"
2659: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2660: stepName = "profile3.Relations2d.AddKeypoint"
2661: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2662: stepName = "profile3.Relations2d.AddFix"
2663: profile3.Relations2d.AddFix(line4)
2664: stepName = "profile3.Relations2d.AddFix"
2665: profile3.Relations2d.AddFix(line6)
2666: stepName = "profile3.Dimensions.Constraint"
2667: profile3.Dimensions.Constraint = False
2668: stepName = "profile3.Dimensions.AddLength"
2669: dimension8 = profile3.Dimensions.AddLength(line4)
2670: stepName = "profile3.Dimensions.AddLength"
2671: dimension9 = profile3.Dimensions.AddLength(line5)
2672: stepName = "profile3.End"
2673: validation10 = profile3.[End](12)
2674: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2675: stepName = "profile3.Visible"
2676: profile3.Visible = False
2677: stepName = "helpers.BodyVolume"
2678: volume11 = BodyVolume(doc)
2679: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2680: array42 = TypedArray("Profile", New Object() {profile3})
2681: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
2682: stepName = "helpers.CheckFeature"
2683: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2684: stepName = "model.ExtrudedProtrusions.Item"
2685: feature12 = model.ExtrudedProtrusions.Item(1)
2686: stepName = "helpers.FaceAt"
2687: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2688: stepName = "doc.RefPlanes.AddParallelByDistance"
2689: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2690: stepName = "doc.ProfileSets.Add"
2691: ps15 = doc.ProfileSets.Add()
2692: stepName = "ps15.Profiles.Add"
2693: profile16 = ps15.Profiles.Add(plane14)
2694: stepName = "profile16.Holes2d.Add"
2695: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2696: stepName = "profile16.End"
2697: validation18 = profile16.[End](1)
2698: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2699: stepName = "profile16.Visible"
2700: profile16.Visible = False
2701: stepName = "doc.HoleDataCollection.Add"
2702: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2703: stepName = "helpers.BodyVolume"
2704: volume21 = BodyVolume(doc)
2705: stepName = "model.Holes.AddThroughAll"
2706: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2707: stepName = "helpers.CheckFeature"
2708: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2709: stepName = "helpers.BasePlane"
2710: plane22 = BasePlane(doc, "XY")
2711: stepName = "helpers.BodyVolume"
2712: volume24 = BodyVolume(doc)
2713: stepName = "model.Patterns.AddByRectangular"
2714: array43 = TypedArray("Hole", New Object() {hole20})
2715: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2716: stepName = "helpers.CheckFeature"
2717: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
2719: stepName = "helpers.BasePlane"
2720: plane1 = BasePlane(doc, "XY")
2721: stepName = "doc.ProfileSets.Add"
2722: ps2 = doc.ProfileSets.Add()
2723: stepName = "ps2.Profiles.Add"
2724: profile3 = ps2.Profiles.Add(plane1)
2725: stepName = "profile3.Circles2d.AddByCenterRadius"
2726: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2727: stepName = "profile3.Relations2d.AddFix"
2728: profile3.Relations2d.AddFix(circle4)
2729: stepName = "profile3.Dimensions.Constraint"
2730: profile3.Dimensions.Constraint = False
2731: stepName = "profile3.Dimensions.AddCircularDiameter"
2732: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2733: stepName = "profile3.End"
2734: validation6 = profile3.[End](12)
2735: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2736: stepName = "profile3.Visible"
2737: profile3.Visible = False
2738: stepName = "helpers.BodyVolume"
2739: volume7 = BodyVolume(doc)
2740: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2741: array44 = TypedArray("Profile", New Object() {profile3})
2742: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
2743: stepName = "helpers.CheckFeature"
2744: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2745: stepName = "model.ExtrudedProtrusions.Item"
2746: feature8 = model.ExtrudedProtrusions.Item(1)
2747: stepName = "helpers.FaceAt"
2748: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2749: stepName = "doc.RefPlanes.AddParallelByDistance"
2750: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2751: stepName = "doc.ProfileSets.Add"
2752: ps11 = doc.ProfileSets.Add()
2753: stepName = "ps11.Profiles.Add"
2754: profile12 = ps11.Profiles.Add(plane10)
2755: stepName = "profile12.Holes2d.Add"
2756: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2757: stepName = "profile12.End"
2758: validation14 = profile12.[End](1)
2759: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2760: stepName = "profile12.Visible"
2761: profile12.Visible = False
2762: stepName = "doc.HoleDataCollection.Add"
2763: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2764: stepName = "helpers.BodyVolume"
2765: volume17 = BodyVolume(doc)
2766: stepName = "model.Holes.AddThroughAll"
2767: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2768: stepName = "helpers.CheckFeature"
2769: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2770: stepName = "helpers.BasePlane"
2771: plane18 = BasePlane(doc, "XY")
2772: stepName = "helpers.BodyVolume"
2773: volume20 = BodyVolume(doc)
2774: stepName = "model.Patterns.AddByCircular"
2775: array45 = TypedArray("Hole", New Object() {hole16})
2776: array46 = TypedArray("Double", New Object() {0, 0, 0})
2777: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2778: stepName = "helpers.CheckFeature"
2779: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
2781: stepName = "helpers.BasePlane"
2782: plane1 = BasePlane(doc, "XY")
2783: stepName = "doc.ProfileSets.Add"
2784: ps2 = doc.ProfileSets.Add()
2785: stepName = "ps2.Profiles.Add"
2786: profile3 = ps2.Profiles.Add(plane1)
2787: stepName = "profile3.Circles2d.AddByCenterRadius"
2788: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2789: stepName = "profile3.Relations2d.AddFix"
2790: profile3.Relations2d.AddFix(circle4)
2791: stepName = "profile3.Dimensions.Constraint"
2792: profile3.Dimensions.Constraint = False
2793: stepName = "profile3.Dimensions.AddCircularDiameter"
2794: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2795: stepName = "profile3.End"
2796: validation6 = profile3.[End](12)
2797: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2798: stepName = "profile3.Visible"
2799: profile3.Visible = False
2800: stepName = "helpers.BodyVolume"
2801: volume7 = BodyVolume(doc)
2802: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2803: array47 = TypedArray("Profile", New Object() {profile3})
2804: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
2805: stepName = "helpers.CheckFeature"
2806: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2807: stepName = "model.ExtrudedProtrusions.Item"
2808: feature8 = model.ExtrudedProtrusions.Item(1)
2809: stepName = "helpers.FaceAt"
2810: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2811: stepName = "doc.RefPlanes.AddParallelByDistance"
2812: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2813: stepName = "doc.ProfileSets.Add"
2814: ps11 = doc.ProfileSets.Add()
2815: stepName = "ps11.Profiles.Add"
2816: profile12 = ps11.Profiles.Add(plane10)
2817: stepName = "profile12.Holes2d.Add"
2818: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2819: stepName = "profile12.End"
2820: validation14 = profile12.[End](1)
2821: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2822: stepName = "profile12.Visible"
2823: profile12.Visible = False
2824: stepName = "doc.HoleDataCollection.Add"
2825: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2826: stepName = "helpers.BodyVolume"
2827: volume17 = BodyVolume(doc)
2828: stepName = "model.Holes.AddThroughAll"
2829: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2830: stepName = "helpers.CheckFeature"
2831: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2832: stepName = "helpers.BasePlane"
2833: plane18 = BasePlane(doc, "XY")
2834: stepName = "helpers.BodyVolume"
2835: volume20 = BodyVolume(doc)
2836: stepName = "model.Patterns.AddByCircular"
2837: array48 = TypedArray("Hole", New Object() {hole16})
2838: array49 = TypedArray("Double", New Object() {0, 0, 0})
2839: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2840: stepName = "helpers.CheckFeature"
2841: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
2843: stepName = "helpers.BasePlane"
2844: plane1 = BasePlane(doc, "XY")
2845: stepName = "doc.ProfileSets.Add"
2846: ps2 = doc.ProfileSets.Add()
2847: stepName = "ps2.Profiles.Add"
2848: profile3 = ps2.Profiles.Add(plane1)
2849: stepName = "profile3.Lines2d.AddBy2Points"
2850: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2851: stepName = "profile3.Lines2d.AddBy2Points"
2852: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2853: stepName = "profile3.Lines2d.AddBy2Points"
2854: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2855: stepName = "profile3.Lines2d.AddBy2Points"
2856: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2857: stepName = "profile3.Relations2d.AddKeypoint"
2858: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2859: stepName = "profile3.Relations2d.AddKeypoint"
2860: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2861: stepName = "profile3.Relations2d.AddKeypoint"
2862: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2863: stepName = "profile3.Relations2d.AddKeypoint"
2864: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2865: stepName = "profile3.Relations2d.AddFix"
2866: profile3.Relations2d.AddFix(line4)
2867: stepName = "profile3.Relations2d.AddFix"
2868: profile3.Relations2d.AddFix(line6)
2869: stepName = "profile3.Dimensions.Constraint"
2870: profile3.Dimensions.Constraint = False
2871: stepName = "profile3.Dimensions.AddLength"
2872: dimension8 = profile3.Dimensions.AddLength(line4)
2873: stepName = "profile3.Dimensions.AddLength"
2874: dimension9 = profile3.Dimensions.AddLength(line5)
2875: stepName = "profile3.End"
2876: validation10 = profile3.[End](12)
2877: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2878: stepName = "profile3.Visible"
2879: profile3.Visible = False
2880: stepName = "helpers.BodyVolume"
2881: volume11 = BodyVolume(doc)
2882: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2883: array50 = TypedArray("Profile", New Object() {profile3})
2884: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
2885: stepName = "helpers.CheckFeature"
2886: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2887: stepName = "model.ExtrudedProtrusions.Item"
2888: feature12 = model.ExtrudedProtrusions.Item(1)
2889: stepName = "helpers.FaceAt"
2890: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2891: stepName = "doc.RefPlanes.AddParallelByDistance"
2892: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2893: stepName = "doc.ProfileSets.Add"
2894: ps15 = doc.ProfileSets.Add()
2895: stepName = "ps15.Profiles.Add"
2896: profile16 = ps15.Profiles.Add(plane14)
2897: stepName = "profile16.Lines2d.AddBy2Points"
2898: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
2899: stepName = "profile16.Lines2d.AddBy2Points"
2900: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
2901: stepName = "profile16.Lines2d.AddBy2Points"
2902: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
2903: stepName = "profile16.Lines2d.AddBy2Points"
2904: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
2905: stepName = "profile16.Relations2d.AddKeypoint"
2906: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2907: stepName = "profile16.Relations2d.AddKeypoint"
2908: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2909: stepName = "profile16.Relations2d.AddKeypoint"
2910: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2911: stepName = "profile16.Relations2d.AddKeypoint"
2912: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2913: stepName = "profile16.Relations2d.AddFix"
2914: profile16.Relations2d.AddFix(line17)
2915: stepName = "profile16.Relations2d.AddFix"
2916: profile16.Relations2d.AddFix(line19)
2917: stepName = "profile16.Dimensions.Constraint"
2918: profile16.Dimensions.Constraint = False
2919: stepName = "profile16.Dimensions.AddLength"
2920: dimension21 = profile16.Dimensions.AddLength(line17)
2921: stepName = "profile16.Dimensions.AddLength"
2922: dimension22 = profile16.Dimensions.AddLength(line18)
2923: stepName = "profile16.End"
2924: validation23 = profile16.[End](1)
2925: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2926: stepName = "profile16.Visible"
2927: profile16.Visible = False
2928: stepName = "helpers.BodyVolume"
2929: volume25 = BodyVolume(doc)
2930: stepName = "model.ExtrudedProtrusions.AddFinite"
2931: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2932: stepName = "helpers.CheckFeature"
2933: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2934: stepName = "helpers.BasePlane"
2935: plane26 = BasePlane(doc, "XZ")
2936: stepName = "helpers.BodyVolume"
2937: volume28 = BodyVolume(doc)
2938: stepName = "model.MirrorCopies.Add"
2939: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2940: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
2941: stepName = "helpers.CheckFeature"
2942: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
2944: stepName = "helpers.BasePlane"
2945: plane1 = BasePlane(doc, "XY")
2946: stepName = "doc.ProfileSets.Add"
2947: ps2 = doc.ProfileSets.Add()
2948: stepName = "ps2.Profiles.Add"
2949: profile3 = ps2.Profiles.Add(plane1)
2950: stepName = "profile3.Lines2d.AddBy2Points"
2951: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2952: stepName = "profile3.Lines2d.AddBy2Points"
2953: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2954: stepName = "profile3.Lines2d.AddBy2Points"
2955: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2956: stepName = "profile3.Lines2d.AddBy2Points"
2957: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2958: stepName = "profile3.Relations2d.AddKeypoint"
2959: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2960: stepName = "profile3.Relations2d.AddKeypoint"
2961: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2962: stepName = "profile3.Relations2d.AddKeypoint"
2963: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2964: stepName = "profile3.Relations2d.AddKeypoint"
2965: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2966: stepName = "profile3.Relations2d.AddFix"
2967: profile3.Relations2d.AddFix(line4)
2968: stepName = "profile3.Relations2d.AddFix"
2969: profile3.Relations2d.AddFix(line6)
2970: stepName = "profile3.Dimensions.Constraint"
2971: profile3.Dimensions.Constraint = False
2972: stepName = "profile3.Dimensions.AddLength"
2973: dimension8 = profile3.Dimensions.AddLength(line4)
2974: stepName = "profile3.Dimensions.AddLength"
2975: dimension9 = profile3.Dimensions.AddLength(line5)
2976: stepName = "profile3.End"
2977: validation10 = profile3.[End](12)
2978: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2979: stepName = "profile3.Visible"
2980: profile3.Visible = False
2981: stepName = "helpers.BodyVolume"
2982: volume11 = BodyVolume(doc)
2983: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2984: array52 = TypedArray("Profile", New Object() {profile3})
2985: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
2986: stepName = "helpers.CheckFeature"
2987: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2988: stepName = "model.ExtrudedProtrusions.Item"
2989: feature12 = model.ExtrudedProtrusions.Item(1)
2990: stepName = "helpers.FaceAt"
2991: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2992: stepName = "doc.RefPlanes.AddParallelByDistance"
2993: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2994: stepName = "doc.ProfileSets.Add"
2995: ps15 = doc.ProfileSets.Add()
2996: stepName = "ps15.Profiles.Add"
2997: profile16 = ps15.Profiles.Add(plane14)
2998: stepName = "profile16.Lines2d.AddBy2Points"
2999: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
3000: stepName = "profile16.Lines2d.AddBy2Points"
3001: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
3002: stepName = "profile16.Lines2d.AddBy2Points"
3003: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
3004: stepName = "profile16.Lines2d.AddBy2Points"
3005: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
3006: stepName = "profile16.Relations2d.AddKeypoint"
3007: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3008: stepName = "profile16.Relations2d.AddKeypoint"
3009: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3010: stepName = "profile16.Relations2d.AddKeypoint"
3011: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3012: stepName = "profile16.Relations2d.AddKeypoint"
3013: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3014: stepName = "profile16.Relations2d.AddFix"
3015: profile16.Relations2d.AddFix(line17)
3016: stepName = "profile16.Relations2d.AddFix"
3017: profile16.Relations2d.AddFix(line19)
3018: stepName = "profile16.Dimensions.Constraint"
3019: profile16.Dimensions.Constraint = False
3020: stepName = "profile16.Dimensions.AddLength"
3021: dimension21 = profile16.Dimensions.AddLength(line17)
3022: stepName = "profile16.Dimensions.AddLength"
3023: dimension22 = profile16.Dimensions.AddLength(line18)
3024: stepName = "profile16.End"
3025: validation23 = profile16.[End](1)
3026: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3027: stepName = "profile16.Visible"
3028: profile16.Visible = False
3029: stepName = "helpers.BodyVolume"
3030: volume25 = BodyVolume(doc)
3031: stepName = "model.ExtrudedProtrusions.AddFinite"
3032: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3033: stepName = "helpers.CheckFeature"
3034: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3035: stepName = "helpers.BasePlane"
3036: plane26 = BasePlane(doc, "XZ")
3037: stepName = "helpers.BodyVolume"
3038: volume28 = BodyVolume(doc)
3039: stepName = "model.MirrorCopies.Add"
3040: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
3041: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
3042: stepName = "helpers.CheckFeature"
3043: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
3045: stepName = "helpers.BasePlane"
3046: plane1 = BasePlane(doc, "XY")
3047: stepName = "doc.ProfileSets.Add"
3048: ps2 = doc.ProfileSets.Add()
3049: stepName = "ps2.Profiles.Add"
3050: profile3 = ps2.Profiles.Add(plane1)
3051: stepName = "profile3.Lines2d.AddBy2Points"
3052: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3053: stepName = "profile3.Dimensions.Constraint"
3054: profile3.Dimensions.Constraint = False
3055: stepName = "profile3.Dimensions.AddLength"
3056: dimension5 = profile3.Dimensions.AddLength(line4)
3057: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3058: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3059: stepName = "profile3.Dimensions.Constraint"
3060: profile3.Dimensions.Constraint = False
3061: stepName = "profile3.Dimensions.AddCircularDiameter"
3062: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3063: stepName = "profile3.Lines2d.AddBy2Points"
3064: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3065: stepName = "profile3.Dimensions.Constraint"
3066: profile3.Dimensions.Constraint = False
3067: stepName = "profile3.Dimensions.AddLength"
3068: dimension9 = profile3.Dimensions.AddLength(line8)
3069: stepName = "profile3.Relations2d.AddKeypoint"
3070: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3071: stepName = "profile3.Relations2d.AddKeypoint"
3072: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3073: stepName = "profile3.Relations2d.AddFix"
3074: profile3.Relations2d.AddFix(line4)
3075: stepName = "profile3.End"
3076: validation10 = profile3.[End](12)
3077: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3078: stepName = "profile3.Visible"
3079: profile3.Visible = False
3080: stepName = "helpers.BasePlane"
3081: plane11 = BasePlane(doc, "YZ")
3082: stepName = "doc.ProfileSets.Add"
3083: ps12 = doc.ProfileSets.Add()
3084: stepName = "ps12.Profiles.Add"
3085: profile13 = ps12.Profiles.Add(plane11)
3086: stepName = "profile13.Circles2d.AddByCenterRadius"
3087: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
3088: stepName = "profile13.Relations2d.AddFix"
3089: profile13.Relations2d.AddFix(circle14)
3090: stepName = "profile13.Dimensions.Constraint"
3091: profile13.Dimensions.Constraint = False
3092: stepName = "profile13.Dimensions.AddCircularDiameter"
3093: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3094: stepName = "profile13.End"
3095: validation16 = profile13.[End](1)
3096: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3097: stepName = "profile13.Visible"
3098: profile13.Visible = False
3099: stepName = "helpers.BodyVolume"
3100: volume17 = BodyVolume(doc)
3101: stepName = "doc.Models.AddSweptProtrusion"
3102: array54 = TypedArray("Profile", New Object() {profile3})
3103: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3104: array56 = TypedArray("Profile", New Object() {profile13})
3105: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3106: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3107: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3108: stepName = "helpers.CheckFeature"
3109: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3110: stepName = "model.SweptProtrusions.Item"
3111: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
3113: stepName = "helpers.BasePlane"
3114: plane1 = BasePlane(doc, "XY")
3115: stepName = "doc.ProfileSets.Add"
3116: ps2 = doc.ProfileSets.Add()
3117: stepName = "ps2.Profiles.Add"
3118: profile3 = ps2.Profiles.Add(plane1)
3119: stepName = "profile3.Lines2d.AddBy2Points"
3120: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3121: stepName = "profile3.Dimensions.Constraint"
3122: profile3.Dimensions.Constraint = False
3123: stepName = "profile3.Dimensions.AddLength"
3124: dimension5 = profile3.Dimensions.AddLength(line4)
3125: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3126: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3127: stepName = "profile3.Dimensions.Constraint"
3128: profile3.Dimensions.Constraint = False
3129: stepName = "profile3.Dimensions.AddCircularDiameter"
3130: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3131: stepName = "profile3.Lines2d.AddBy2Points"
3132: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3133: stepName = "profile3.Dimensions.Constraint"
3134: profile3.Dimensions.Constraint = False
3135: stepName = "profile3.Dimensions.AddLength"
3136: dimension9 = profile3.Dimensions.AddLength(line8)
3137: stepName = "profile3.Relations2d.AddKeypoint"
3138: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3139: stepName = "profile3.Relations2d.AddKeypoint"
3140: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3141: stepName = "profile3.Relations2d.AddFix"
3142: profile3.Relations2d.AddFix(line4)
3143: stepName = "profile3.End"
3144: validation10 = profile3.[End](12)
3145: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3146: stepName = "profile3.Visible"
3147: profile3.Visible = False
3148: stepName = "helpers.BasePlane"
3149: plane11 = BasePlane(doc, "YZ")
3150: stepName = "doc.ProfileSets.Add"
3151: ps12 = doc.ProfileSets.Add()
3152: stepName = "ps12.Profiles.Add"
3153: profile13 = ps12.Profiles.Add(plane11)
3154: stepName = "profile13.Circles2d.AddByCenterRadius"
3155: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
3156: stepName = "profile13.Relations2d.AddFix"
3157: profile13.Relations2d.AddFix(circle14)
3158: stepName = "profile13.Dimensions.Constraint"
3159: profile13.Dimensions.Constraint = False
3160: stepName = "profile13.Dimensions.AddCircularDiameter"
3161: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3162: stepName = "profile13.End"
3163: validation16 = profile13.[End](1)
3164: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3165: stepName = "profile13.Visible"
3166: profile13.Visible = False
3167: stepName = "helpers.BodyVolume"
3168: volume17 = BodyVolume(doc)
3169: stepName = "doc.Models.AddSweptProtrusion"
3170: array59 = TypedArray("Profile", New Object() {profile3})
3171: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3172: array61 = TypedArray("Profile", New Object() {profile13})
3173: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3174: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3175: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3176: stepName = "helpers.CheckFeature"
3177: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3178: stepName = "model.SweptProtrusions.Item"
3179: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
3181: stepName = "helpers.BasePlane"
3182: plane1 = BasePlane(doc, "XY")
3183: stepName = "doc.ProfileSets.Add"
3184: ps2 = doc.ProfileSets.Add()
3185: stepName = "ps2.Profiles.Add"
3186: profile3 = ps2.Profiles.Add(plane1)
3187: stepName = "profile3.Lines2d.AddBy2Points"
3188: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3189: stepName = "profile3.Lines2d.AddBy2Points"
3190: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3191: stepName = "profile3.Lines2d.AddBy2Points"
3192: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3193: stepName = "profile3.Lines2d.AddBy2Points"
3194: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3195: stepName = "profile3.Relations2d.AddKeypoint"
3196: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3197: stepName = "profile3.Relations2d.AddKeypoint"
3198: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3199: stepName = "profile3.Relations2d.AddKeypoint"
3200: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3201: stepName = "profile3.Relations2d.AddKeypoint"
3202: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3203: stepName = "profile3.Relations2d.AddFix"
3204: profile3.Relations2d.AddFix(line4)
3205: stepName = "profile3.Relations2d.AddFix"
3206: profile3.Relations2d.AddFix(line6)
3207: stepName = "profile3.Dimensions.Constraint"
3208: profile3.Dimensions.Constraint = False
3209: stepName = "profile3.Dimensions.AddLength"
3210: dimension8 = profile3.Dimensions.AddLength(line4)
3211: stepName = "profile3.Dimensions.AddLength"
3212: dimension9 = profile3.Dimensions.AddLength(line5)
3213: stepName = "profile3.End"
3214: validation10 = profile3.[End](1)
3215: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3216: stepName = "profile3.Visible"
3217: profile3.Visible = False
3218: stepName = "helpers.BasePlane"
3219: plane11 = BasePlane(doc, "XY")
3220: stepName = "doc.RefPlanes.AddParallelByDistance"
3221: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
3222: stepName = "doc.ProfileSets.Add"
3223: ps13 = doc.ProfileSets.Add()
3224: stepName = "ps13.Profiles.Add"
3225: profile14 = ps13.Profiles.Add(plane12)
3226: stepName = "profile14.Circles2d.AddByCenterRadius"
3227: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
3228: stepName = "profile14.Relations2d.AddFix"
3229: profile14.Relations2d.AddFix(circle15)
3230: stepName = "profile14.Dimensions.Constraint"
3231: profile14.Dimensions.Constraint = False
3232: stepName = "profile14.Dimensions.AddCircularDiameter"
3233: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3234: stepName = "profile14.End"
3235: validation17 = profile14.[End](1)
3236: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3237: stepName = "profile14.Visible"
3238: profile14.Visible = False
3239: stepName = "helpers.ValidateLoftSections"
3240: array64 = TypedArray("Profile", New Object() {profile3, profile14})
3241: array65 = TypedArray("Object", New Object() {plane1, plane12})
3242: ValidateLoftSections(array64, array65)
3243: stepName = "helpers.BodyVolume"
3244: volume18 = BodyVolume(doc)
3245: stepName = "doc.Models.AddLoftedProtrusion"
3246: array66 = TypedArray("Profile", New Object() {profile3, profile14})
3247: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3248: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3249: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3250: stepName = "helpers.CheckFeature"
3251: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3252: stepName = "model.LoftedProtrusions.Item"
3253: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
3255: stepName = "helpers.BasePlane"
3256: plane1 = BasePlane(doc, "XY")
3257: stepName = "doc.ProfileSets.Add"
3258: ps2 = doc.ProfileSets.Add()
3259: stepName = "ps2.Profiles.Add"
3260: profile3 = ps2.Profiles.Add(plane1)
3261: stepName = "profile3.Lines2d.AddBy2Points"
3262: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3263: stepName = "profile3.Lines2d.AddBy2Points"
3264: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3265: stepName = "profile3.Lines2d.AddBy2Points"
3266: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3267: stepName = "profile3.Lines2d.AddBy2Points"
3268: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3269: stepName = "profile3.Relations2d.AddKeypoint"
3270: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3271: stepName = "profile3.Relations2d.AddKeypoint"
3272: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3273: stepName = "profile3.Relations2d.AddKeypoint"
3274: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3275: stepName = "profile3.Relations2d.AddKeypoint"
3276: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3277: stepName = "profile3.Relations2d.AddFix"
3278: profile3.Relations2d.AddFix(line4)
3279: stepName = "profile3.Relations2d.AddFix"
3280: profile3.Relations2d.AddFix(line6)
3281: stepName = "profile3.Dimensions.Constraint"
3282: profile3.Dimensions.Constraint = False
3283: stepName = "profile3.Dimensions.AddLength"
3284: dimension8 = profile3.Dimensions.AddLength(line4)
3285: stepName = "profile3.Dimensions.AddLength"
3286: dimension9 = profile3.Dimensions.AddLength(line5)
3287: stepName = "profile3.End"
3288: validation10 = profile3.[End](1)
3289: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3290: stepName = "profile3.Visible"
3291: profile3.Visible = False
3292: stepName = "helpers.BasePlane"
3293: plane11 = BasePlane(doc, "XY")
3294: stepName = "doc.RefPlanes.AddParallelByDistance"
3295: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
3296: stepName = "doc.ProfileSets.Add"
3297: ps13 = doc.ProfileSets.Add()
3298: stepName = "ps13.Profiles.Add"
3299: profile14 = ps13.Profiles.Add(plane12)
3300: stepName = "profile14.Circles2d.AddByCenterRadius"
3301: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
3302: stepName = "profile14.Relations2d.AddFix"
3303: profile14.Relations2d.AddFix(circle15)
3304: stepName = "profile14.Dimensions.Constraint"
3305: profile14.Dimensions.Constraint = False
3306: stepName = "profile14.Dimensions.AddCircularDiameter"
3307: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3308: stepName = "profile14.End"
3309: validation17 = profile14.[End](1)
3310: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3311: stepName = "profile14.Visible"
3312: profile14.Visible = False
3313: stepName = "helpers.ValidateLoftSections"
3314: array69 = TypedArray("Profile", New Object() {profile3, profile14})
3315: array70 = TypedArray("Object", New Object() {plane1, plane12})
3316: ValidateLoftSections(array69, array70)
3317: stepName = "helpers.BodyVolume"
3318: volume18 = BodyVolume(doc)
3319: stepName = "doc.Models.AddLoftedProtrusion"
3320: array71 = TypedArray("Profile", New Object() {profile3, profile14})
3321: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3322: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3323: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3324: stepName = "helpers.CheckFeature"
3325: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3326: stepName = "model.LoftedProtrusions.Item"
3327: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
3329: stepName = "helpers.ParametricPlate"
3330: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
3331: stepName = "helpers.CheckFeature"
3332: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
3334: stepName = "helpers.ParametricPlate"
3335: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
3336: stepName = "helpers.CheckFeature"
3337: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
3339: stepName = "helpers.BasePlane"
3340: plane1 = BasePlane(doc, "XY")
3341: stepName = "doc.RefPlanes.AddParallelByDistance"
3342: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
3343: stepName = "doc.ProfileSets.Add"
3344: ps3 = doc.ProfileSets.Add()
3345: stepName = "ps3.Profiles.Add"
3346: profile4 = ps3.Profiles.Add(plane2)
3347: stepName = "profile4.Circles2d.AddByCenterRadius"
3348: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
3349: stepName = "profile4.Relations2d.AddFix"
3350: profile4.Relations2d.AddFix(circle5)
3351: stepName = "profile4.Dimensions.Constraint"
3352: profile4.Dimensions.Constraint = False
3353: stepName = "profile4.Dimensions.AddCircularDiameter"
3354: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3355: stepName = "profile4.End"
3356: validation7 = profile4.[End](12)
3357: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3358: stepName = "profile4.Visible"
3359: profile4.Visible = False
3360: stepName = "helpers.BodyVolume"
3361: volume8 = BodyVolume(doc)
3362: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3363: array74 = TypedArray("Profile", New Object() {profile4})
3364: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
3365: stepName = "helpers.CheckFeature"
3366: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3367: stepName = "model.ExtrudedProtrusions.Item"
3368: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
3370: stepName = "helpers.BasePlane"
3371: plane1 = BasePlane(doc, "XY")
3372: stepName = "doc.RefPlanes.AddParallelByDistance"
3373: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
3374: stepName = "doc.ProfileSets.Add"
3375: ps3 = doc.ProfileSets.Add()
3376: stepName = "ps3.Profiles.Add"
3377: profile4 = ps3.Profiles.Add(plane2)
3378: stepName = "profile4.Circles2d.AddByCenterRadius"
3379: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
3380: stepName = "profile4.Relations2d.AddFix"
3381: profile4.Relations2d.AddFix(circle5)
3382: stepName = "profile4.Dimensions.Constraint"
3383: profile4.Dimensions.Constraint = False
3384: stepName = "profile4.Dimensions.AddCircularDiameter"
3385: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3386: stepName = "profile4.End"
3387: validation7 = profile4.[End](12)
3388: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3389: stepName = "profile4.Visible"
3390: profile4.Visible = False
3391: stepName = "helpers.BodyVolume"
3392: volume8 = BodyVolume(doc)
3393: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3394: array75 = TypedArray("Profile", New Object() {profile4})
3395: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
3396: stepName = "helpers.CheckFeature"
3397: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3398: stepName = "model.ExtrudedProtrusions.Item"
3399: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
3401: stepName = "helpers.Path3D"
3402: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
3403: path1 = Path3D(doc, array76)
3404: stepName = "helpers.BasePlane"
3405: plane2 = BasePlane(doc, "YZ")
3406: stepName = "doc.ProfileSets.Add"
3407: ps3 = doc.ProfileSets.Add()
3408: stepName = "ps3.Profiles.Add"
3409: profile4 = ps3.Profiles.Add(plane2)
3410: stepName = "profile4.Circles2d.AddByCenterRadius"
3411: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3412: stepName = "profile4.Relations2d.AddFix"
3413: profile4.Relations2d.AddFix(circle5)
3414: stepName = "profile4.Dimensions.Constraint"
3415: profile4.Dimensions.Constraint = False
3416: stepName = "profile4.Dimensions.AddCircularDiameter"
3417: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3418: stepName = "profile4.End"
3419: validation7 = profile4.[End](1)
3420: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3421: stepName = "profile4.Visible"
3422: profile4.Visible = False
3423: stepName = "helpers.BodyVolume"
3424: volume8 = BodyVolume(doc)
3425: stepName = "helpers.Sweep3D"
3426: model = Sweep3D(doc, path1, profile4)
3427: stepName = "helpers.CheckFeature"
3428: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3429: stepName = "model.SweptProtrusions.Item"
3430: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
3432: stepName = "helpers.Path3D"
3433: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
3434: path1 = Path3D(doc, array77)
3435: stepName = "helpers.BasePlane"
3436: plane2 = BasePlane(doc, "YZ")
3437: stepName = "doc.ProfileSets.Add"
3438: ps3 = doc.ProfileSets.Add()
3439: stepName = "ps3.Profiles.Add"
3440: profile4 = ps3.Profiles.Add(plane2)
3441: stepName = "profile4.Circles2d.AddByCenterRadius"
3442: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3443: stepName = "profile4.Relations2d.AddFix"
3444: profile4.Relations2d.AddFix(circle5)
3445: stepName = "profile4.Dimensions.Constraint"
3446: profile4.Dimensions.Constraint = False
3447: stepName = "profile4.Dimensions.AddCircularDiameter"
3448: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3449: stepName = "profile4.End"
3450: validation7 = profile4.[End](1)
3451: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3452: stepName = "profile4.Visible"
3453: profile4.Visible = False
3454: stepName = "helpers.BodyVolume"
3455: volume8 = BodyVolume(doc)
3456: stepName = "helpers.Sweep3D"
3457: model = Sweep3D(doc, path1, profile4)
3458: stepName = "helpers.CheckFeature"
3459: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3460: stepName = "model.SweptProtrusions.Item"
3461: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
3463: stepName = "helpers.BasePlane"
3464: plane1 = BasePlane(doc, "XY")
3465: stepName = "doc.ProfileSets.Add"
3466: ps2 = doc.ProfileSets.Add()
3467: stepName = "ps2.Profiles.Add"
3468: profile3 = ps2.Profiles.Add(plane1)
3469: stepName = "profile3.Lines2d.AddBy2Points"
3470: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3471: stepName = "profile3.Lines2d.AddBy2Points"
3472: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3473: stepName = "profile3.Lines2d.AddBy2Points"
3474: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3475: stepName = "profile3.Lines2d.AddBy2Points"
3476: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3477: stepName = "profile3.Relations2d.AddKeypoint"
3478: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3479: stepName = "profile3.Relations2d.AddKeypoint"
3480: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3481: stepName = "profile3.Relations2d.AddKeypoint"
3482: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3483: stepName = "profile3.Relations2d.AddKeypoint"
3484: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3485: stepName = "profile3.Relations2d.AddFix"
3486: profile3.Relations2d.AddFix(line4)
3487: stepName = "profile3.Relations2d.AddFix"
3488: profile3.Relations2d.AddFix(line6)
3489: stepName = "profile3.Dimensions.Constraint"
3490: profile3.Dimensions.Constraint = False
3491: stepName = "profile3.Dimensions.AddLength"
3492: dimension8 = profile3.Dimensions.AddLength(line4)
3493: stepName = "profile3.Dimensions.AddLength"
3494: dimension9 = profile3.Dimensions.AddLength(line5)
3495: stepName = "profile3.End"
3496: validation10 = profile3.[End](12)
3497: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3498: stepName = "profile3.Visible"
3499: profile3.Visible = False
3500: stepName = "helpers.BodyVolume"
3501: volume11 = BodyVolume(doc)
3502: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3503: array78 = TypedArray("Profile", New Object() {profile3})
3504: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
3505: stepName = "helpers.CheckFeature"
3506: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3507: stepName = "model.ExtrudedProtrusions.Item"
3508: feature12 = model.ExtrudedProtrusions.Item(1)
3509: stepName = "helpers.ApplyAppearance"
3510: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
3512: stepName = "helpers.BasePlane"
3513: plane1 = BasePlane(doc, "XY")
3514: stepName = "doc.ProfileSets.Add"
3515: ps2 = doc.ProfileSets.Add()
3516: stepName = "ps2.Profiles.Add"
3517: profile3 = ps2.Profiles.Add(plane1)
3518: stepName = "profile3.Lines2d.AddBy2Points"
3519: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3520: stepName = "profile3.Lines2d.AddBy2Points"
3521: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3522: stepName = "profile3.Lines2d.AddBy2Points"
3523: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3524: stepName = "profile3.Lines2d.AddBy2Points"
3525: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3526: stepName = "profile3.Relations2d.AddKeypoint"
3527: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3528: stepName = "profile3.Relations2d.AddKeypoint"
3529: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3530: stepName = "profile3.Relations2d.AddKeypoint"
3531: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3532: stepName = "profile3.Relations2d.AddKeypoint"
3533: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3534: stepName = "profile3.Relations2d.AddFix"
3535: profile3.Relations2d.AddFix(line4)
3536: stepName = "profile3.Relations2d.AddFix"
3537: profile3.Relations2d.AddFix(line6)
3538: stepName = "profile3.Dimensions.Constraint"
3539: profile3.Dimensions.Constraint = False
3540: stepName = "profile3.Dimensions.AddLength"
3541: dimension8 = profile3.Dimensions.AddLength(line4)
3542: stepName = "profile3.Dimensions.AddLength"
3543: dimension9 = profile3.Dimensions.AddLength(line5)
3544: stepName = "profile3.End"
3545: validation10 = profile3.[End](12)
3546: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3547: stepName = "profile3.Visible"
3548: profile3.Visible = False
3549: stepName = "helpers.BodyVolume"
3550: volume11 = BodyVolume(doc)
3551: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3552: array79 = TypedArray("Profile", New Object() {profile3})
3553: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
3554: stepName = "helpers.CheckFeature"
3555: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3556: stepName = "model.ExtrudedProtrusions.Item"
3557: feature12 = model.ExtrudedProtrusions.Item(1)
3558: stepName = "helpers.ApplyAppearance"
3559: ApplyAppearance(doc, model, "red", "model")
3560: stepName = "helpers.ApplyAppearance"
3561: ApplyAppearance(doc, model, "red", "model")
3562: stepName = "helpers.FaceAt"
3563: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3564: stepName = "helpers.ApplyAppearance"
3565: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
3567: stepName = "helpers.BasePlane"
3568: plane1 = BasePlane(doc, "XY")
3569: stepName = "doc.ProfileSets.Add"
3570: ps2 = doc.ProfileSets.Add()
3571: stepName = "ps2.Profiles.Add"
3572: profile3 = ps2.Profiles.Add(plane1)
3573: stepName = "profile3.Circles2d.AddByCenterRadius"
3574: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
3575: stepName = "profile3.Relations2d.AddFix"
3576: profile3.Relations2d.AddFix(circle4)
3577: stepName = "profile3.Dimensions.Constraint"
3578: profile3.Dimensions.Constraint = False
3579: stepName = "profile3.Dimensions.AddCircularDiameter"
3580: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3581: stepName = "profile3.End"
3582: validation6 = profile3.[End](12)
3583: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3584: stepName = "profile3.Visible"
3585: profile3.Visible = False
3586: stepName = "helpers.BodyVolume"
3587: volume7 = BodyVolume(doc)
3588: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3589: array80 = TypedArray("Profile", New Object() {profile3})
3590: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
3591: stepName = "helpers.CheckFeature"
3592: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3593: stepName = "model.ExtrudedProtrusions.Item"
3594: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
3596: stepName = "helpers.BasePlane"
3597: plane1 = BasePlane(doc, "XY")
3598: stepName = "doc.ProfileSets.Add"
3599: ps2 = doc.ProfileSets.Add()
3600: stepName = "ps2.Profiles.Add"
3601: profile3 = ps2.Profiles.Add(plane1)
3602: stepName = "profile3.Lines2d.AddBy2Points"
3603: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3604: stepName = "profile3.Lines2d.AddBy2Points"
3605: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3606: stepName = "profile3.Lines2d.AddBy2Points"
3607: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3608: stepName = "profile3.Lines2d.AddBy2Points"
3609: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3610: stepName = "profile3.Relations2d.AddKeypoint"
3611: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3612: stepName = "profile3.Relations2d.AddKeypoint"
3613: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3614: stepName = "profile3.Relations2d.AddKeypoint"
3615: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3616: stepName = "profile3.Relations2d.AddKeypoint"
3617: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3618: stepName = "profile3.Relations2d.AddFix"
3619: profile3.Relations2d.AddFix(line4)
3620: stepName = "profile3.Relations2d.AddFix"
3621: profile3.Relations2d.AddFix(line6)
3622: stepName = "profile3.Dimensions.Constraint"
3623: profile3.Dimensions.Constraint = False
3624: stepName = "profile3.Dimensions.AddLength"
3625: dimension8 = profile3.Dimensions.AddLength(line4)
3626: stepName = "profile3.Dimensions.AddLength"
3627: dimension9 = profile3.Dimensions.AddLength(line5)
3628: stepName = "profile3.End"
3629: validation10 = profile3.[End](12)
3630: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3631: stepName = "profile3.Visible"
3632: profile3.Visible = False
3633: stepName = "doc.SetGlobalParameter"
3634: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3635: stepName = "doc.SetGlobalParameter"
3636: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3637: stepName = "doc.SetGlobalParameter"
3638: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3639: stepName = "helpers.BodyVolume"
3640: volume11 = BodyVolume(doc)
3641: stepName = "doc.Models.AddBaseTab"
3642: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3643: stepName = "helpers.CheckFeature"
3644: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
3646: stepName = "helpers.BasePlane"
3647: plane1 = BasePlane(doc, "XY")
3648: stepName = "doc.ProfileSets.Add"
3649: ps2 = doc.ProfileSets.Add()
3650: stepName = "ps2.Profiles.Add"
3651: profile3 = ps2.Profiles.Add(plane1)
3652: stepName = "profile3.Lines2d.AddBy2Points"
3653: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3654: stepName = "profile3.Lines2d.AddBy2Points"
3655: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3656: stepName = "profile3.Lines2d.AddBy2Points"
3657: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3658: stepName = "profile3.Lines2d.AddBy2Points"
3659: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3660: stepName = "profile3.Relations2d.AddKeypoint"
3661: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3662: stepName = "profile3.Relations2d.AddKeypoint"
3663: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3664: stepName = "profile3.Relations2d.AddKeypoint"
3665: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3666: stepName = "profile3.Relations2d.AddKeypoint"
3667: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3668: stepName = "profile3.Relations2d.AddFix"
3669: profile3.Relations2d.AddFix(line4)
3670: stepName = "profile3.Relations2d.AddFix"
3671: profile3.Relations2d.AddFix(line6)
3672: stepName = "profile3.Dimensions.Constraint"
3673: profile3.Dimensions.Constraint = False
3674: stepName = "profile3.Dimensions.AddLength"
3675: dimension8 = profile3.Dimensions.AddLength(line4)
3676: stepName = "profile3.Dimensions.AddLength"
3677: dimension9 = profile3.Dimensions.AddLength(line5)
3678: stepName = "profile3.End"
3679: validation10 = profile3.[End](12)
3680: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3681: stepName = "profile3.Visible"
3682: profile3.Visible = False
3683: stepName = "doc.SetGlobalParameter"
3684: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
3685: stepName = "doc.SetGlobalParameter"
3686: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3687: stepName = "doc.SetGlobalParameter"
3688: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3689: stepName = "helpers.BodyVolume"
3690: volume11 = BodyVolume(doc)
3691: stepName = "doc.Models.AddBaseTab"
3692: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3693: stepName = "helpers.CheckFeature"
3694: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
3696: stepName = "helpers.BasePlane"
3697: plane1 = BasePlane(doc, "XY")
3698: stepName = "doc.ProfileSets.Add"
3699: ps2 = doc.ProfileSets.Add()
3700: stepName = "ps2.Profiles.Add"
3701: profile3 = ps2.Profiles.Add(plane1)
3702: stepName = "profile3.Lines2d.AddBy2Points"
3703: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3704: stepName = "profile3.Lines2d.AddBy2Points"
3705: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3706: stepName = "profile3.Lines2d.AddBy2Points"
3707: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3708: stepName = "profile3.Lines2d.AddBy2Points"
3709: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3710: stepName = "profile3.Relations2d.AddKeypoint"
3711: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3712: stepName = "profile3.Relations2d.AddKeypoint"
3713: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3714: stepName = "profile3.Relations2d.AddKeypoint"
3715: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3716: stepName = "profile3.Relations2d.AddKeypoint"
3717: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3718: stepName = "profile3.Relations2d.AddFix"
3719: profile3.Relations2d.AddFix(line4)
3720: stepName = "profile3.Relations2d.AddFix"
3721: profile3.Relations2d.AddFix(line6)
3722: stepName = "profile3.Dimensions.Constraint"
3723: profile3.Dimensions.Constraint = False
3724: stepName = "profile3.Dimensions.AddLength"
3725: dimension8 = profile3.Dimensions.AddLength(line4)
3726: stepName = "profile3.Dimensions.AddLength"
3727: dimension9 = profile3.Dimensions.AddLength(line5)
3728: stepName = "profile3.End"
3729: validation10 = profile3.[End](12)
3730: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3731: stepName = "profile3.Visible"
3732: profile3.Visible = False
3733: stepName = "doc.SetGlobalParameter"
3734: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3735: stepName = "doc.SetGlobalParameter"
3736: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3737: stepName = "doc.SetGlobalParameter"
3738: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3739: stepName = "helpers.BodyVolume"
3740: volume11 = BodyVolume(doc)
3741: stepName = "doc.Models.AddBaseTab"
3742: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3743: stepName = "helpers.CheckFeature"
3744: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3745: stepName = "helpers.EdgeAt"
3746: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3747: stepName = "helpers.FlangeDiagnostic"
3748: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
3749: stepName = "helpers.BodyVolume"
3750: volume15 = BodyVolume(doc)
3751: stepName = "model.MultiEdgeFlanges.Add"
3752: array81 = TypedArray("Object", New Object() {edge12})
3753: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3754: stepName = "helpers.CheckFeature"
3755: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
3757: stepName = "helpers.BasePlane"
3758: plane1 = BasePlane(doc, "XY")
3759: stepName = "doc.ProfileSets.Add"
3760: ps2 = doc.ProfileSets.Add()
3761: stepName = "ps2.Profiles.Add"
3762: profile3 = ps2.Profiles.Add(plane1)
3763: stepName = "profile3.Lines2d.AddBy2Points"
3764: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3765: stepName = "profile3.Lines2d.AddBy2Points"
3766: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3767: stepName = "profile3.Lines2d.AddBy2Points"
3768: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3769: stepName = "profile3.Lines2d.AddBy2Points"
3770: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3771: stepName = "profile3.Relations2d.AddKeypoint"
3772: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3773: stepName = "profile3.Relations2d.AddKeypoint"
3774: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3775: stepName = "profile3.Relations2d.AddKeypoint"
3776: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3777: stepName = "profile3.Relations2d.AddKeypoint"
3778: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3779: stepName = "profile3.Relations2d.AddFix"
3780: profile3.Relations2d.AddFix(line4)
3781: stepName = "profile3.Relations2d.AddFix"
3782: profile3.Relations2d.AddFix(line6)
3783: stepName = "profile3.Dimensions.Constraint"
3784: profile3.Dimensions.Constraint = False
3785: stepName = "profile3.Dimensions.AddLength"
3786: dimension8 = profile3.Dimensions.AddLength(line4)
3787: stepName = "profile3.Dimensions.AddLength"
3788: dimension9 = profile3.Dimensions.AddLength(line5)
3789: stepName = "profile3.End"
3790: validation10 = profile3.[End](12)
3791: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3792: stepName = "profile3.Visible"
3793: profile3.Visible = False
3794: stepName = "doc.SetGlobalParameter"
3795: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3796: stepName = "doc.SetGlobalParameter"
3797: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3798: stepName = "doc.SetGlobalParameter"
3799: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3800: stepName = "helpers.BodyVolume"
3801: volume11 = BodyVolume(doc)
3802: stepName = "doc.Models.AddBaseTab"
3803: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3804: stepName = "helpers.CheckFeature"
3805: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3806: stepName = "helpers.EdgeAt"
3807: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3808: stepName = "helpers.FlangeDiagnostic"
3809: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
3810: stepName = "helpers.BodyVolume"
3811: volume15 = BodyVolume(doc)
3812: stepName = "model.MultiEdgeFlanges.Add"
3813: array82 = TypedArray("Object", New Object() {edge12})
3814: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3815: stepName = "helpers.CheckFeature"
3816: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
3818: stepName = "helpers.BasePlane"
3819: plane1 = BasePlane(doc, "XY")
3820: stepName = "doc.ProfileSets.Add"
3821: ps2 = doc.ProfileSets.Add()
3822: stepName = "ps2.Profiles.Add"
3823: profile3 = ps2.Profiles.Add(plane1)
3824: stepName = "profile3.Lines2d.AddBy2Points"
3825: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3826: stepName = "profile3.Lines2d.AddBy2Points"
3827: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3828: stepName = "profile3.Lines2d.AddBy2Points"
3829: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3830: stepName = "profile3.Lines2d.AddBy2Points"
3831: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3832: stepName = "profile3.Relations2d.AddKeypoint"
3833: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3834: stepName = "profile3.Relations2d.AddKeypoint"
3835: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3836: stepName = "profile3.Relations2d.AddKeypoint"
3837: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3838: stepName = "profile3.Relations2d.AddKeypoint"
3839: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3840: stepName = "profile3.Relations2d.AddFix"
3841: profile3.Relations2d.AddFix(line4)
3842: stepName = "profile3.Relations2d.AddFix"
3843: profile3.Relations2d.AddFix(line6)
3844: stepName = "profile3.Dimensions.Constraint"
3845: profile3.Dimensions.Constraint = False
3846: stepName = "profile3.Dimensions.AddLength"
3847: dimension8 = profile3.Dimensions.AddLength(line4)
3848: stepName = "profile3.Dimensions.AddLength"
3849: dimension9 = profile3.Dimensions.AddLength(line5)
3850: stepName = "profile3.End"
3851: validation10 = profile3.[End](12)
3852: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3853: stepName = "profile3.Visible"
3854: profile3.Visible = False
3855: stepName = "doc.SetGlobalParameter"
3856: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3857: stepName = "doc.SetGlobalParameter"
3858: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3859: stepName = "doc.SetGlobalParameter"
3860: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3861: stepName = "helpers.BodyVolume"
3862: volume11 = BodyVolume(doc)
3863: stepName = "doc.Models.AddBaseTab"
3864: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3865: stepName = "helpers.CheckFeature"
3866: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3867: stepName = "helpers.EdgeAt"
3868: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3869: stepName = "helpers.FlangeDiagnostic"
3870: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
3871: stepName = "helpers.BodyVolume"
3872: volume15 = BodyVolume(doc)
3873: stepName = "model.MultiEdgeFlanges.Add"
3874: array83 = TypedArray("Object", New Object() {edge12})
3875: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3876: stepName = "helpers.CheckFeature"
3877: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
3879: stepName = "helpers.BasePlane"
3880: plane1 = BasePlane(doc, "XY")
3881: stepName = "doc.ProfileSets.Add"
3882: ps2 = doc.ProfileSets.Add()
3883: stepName = "ps2.Profiles.Add"
3884: profile3 = ps2.Profiles.Add(plane1)
3885: stepName = "profile3.Lines2d.AddBy2Points"
3886: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3887: stepName = "profile3.Lines2d.AddBy2Points"
3888: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3889: stepName = "profile3.Lines2d.AddBy2Points"
3890: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3891: stepName = "profile3.Lines2d.AddBy2Points"
3892: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3893: stepName = "profile3.Relations2d.AddKeypoint"
3894: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3895: stepName = "profile3.Relations2d.AddKeypoint"
3896: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3897: stepName = "profile3.Relations2d.AddKeypoint"
3898: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3899: stepName = "profile3.Relations2d.AddKeypoint"
3900: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3901: stepName = "profile3.Relations2d.AddFix"
3902: profile3.Relations2d.AddFix(line4)
3903: stepName = "profile3.Relations2d.AddFix"
3904: profile3.Relations2d.AddFix(line6)
3905: stepName = "profile3.Dimensions.Constraint"
3906: profile3.Dimensions.Constraint = False
3907: stepName = "profile3.Dimensions.AddLength"
3908: dimension8 = profile3.Dimensions.AddLength(line4)
3909: stepName = "profile3.Dimensions.AddLength"
3910: dimension9 = profile3.Dimensions.AddLength(line5)
3911: stepName = "profile3.End"
3912: validation10 = profile3.[End](12)
3913: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3914: stepName = "profile3.Visible"
3915: profile3.Visible = False
3916: stepName = "doc.SetGlobalParameter"
3917: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3918: stepName = "doc.SetGlobalParameter"
3919: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3920: stepName = "doc.SetGlobalParameter"
3921: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3922: stepName = "helpers.BodyVolume"
3923: volume11 = BodyVolume(doc)
3924: stepName = "doc.Models.AddBaseTab"
3925: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3926: stepName = "helpers.CheckFeature"
3927: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3928: stepName = "helpers.EdgeAt"
3929: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3930: stepName = "helpers.FlangeDiagnostic"
3931: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
3932: stepName = "helpers.BodyVolume"
3933: volume15 = BodyVolume(doc)
3934: stepName = "model.MultiEdgeFlanges.Add"
3935: array84 = TypedArray("Object", New Object() {edge12})
3936: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igLeft"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3937: stepName = "helpers.CheckFeature"
3938: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
3940: stepName = "helpers.BasePlane"
3941: plane1 = BasePlane(doc, "XY")
3942: stepName = "doc.ProfileSets.Add"
3943: ps2 = doc.ProfileSets.Add()
3944: stepName = "ps2.Profiles.Add"
3945: profile3 = ps2.Profiles.Add(plane1)
3946: stepName = "profile3.Lines2d.AddBy2Points"
3947: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3948: stepName = "profile3.Lines2d.AddBy2Points"
3949: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3950: stepName = "profile3.Lines2d.AddBy2Points"
3951: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3952: stepName = "profile3.Lines2d.AddBy2Points"
3953: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3954: stepName = "profile3.Relations2d.AddKeypoint"
3955: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3956: stepName = "profile3.Relations2d.AddKeypoint"
3957: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3958: stepName = "profile3.Relations2d.AddKeypoint"
3959: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3960: stepName = "profile3.Relations2d.AddKeypoint"
3961: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3962: stepName = "profile3.Relations2d.AddFix"
3963: profile3.Relations2d.AddFix(line4)
3964: stepName = "profile3.Relations2d.AddFix"
3965: profile3.Relations2d.AddFix(line6)
3966: stepName = "profile3.Dimensions.Constraint"
3967: profile3.Dimensions.Constraint = False
3968: stepName = "profile3.Dimensions.AddLength"
3969: dimension8 = profile3.Dimensions.AddLength(line4)
3970: stepName = "profile3.Dimensions.AddLength"
3971: dimension9 = profile3.Dimensions.AddLength(line5)
3972: stepName = "profile3.End"
3973: validation10 = profile3.[End](12)
3974: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3975: stepName = "profile3.Visible"
3976: profile3.Visible = False
3977: stepName = "doc.SetGlobalParameter"
3978: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3979: stepName = "doc.SetGlobalParameter"
3980: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3981: stepName = "doc.SetGlobalParameter"
3982: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3983: stepName = "helpers.BodyVolume"
3984: volume11 = BodyVolume(doc)
3985: stepName = "doc.Models.AddBaseTab"
3986: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3987: stepName = "helpers.CheckFeature"
3988: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3989: stepName = "helpers.EdgeAt"
3990: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3991: stepName = "helpers.FlangeDiagnostic"
3992: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
3993: stepName = "helpers.BodyVolume"
3994: volume15 = BodyVolume(doc)
3995: stepName = "model.MultiEdgeFlanges.Add"
3996: array85 = TypedArray("Object", New Object() {edge12})
3997: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3998: stepName = "helpers.CheckFeature"
3999: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
4001: stepName = "helpers.BasePlane"
4002: plane1 = BasePlane(doc, "XY")
4003: stepName = "doc.ProfileSets.Add"
4004: ps2 = doc.ProfileSets.Add()
4005: stepName = "ps2.Profiles.Add"
4006: profile3 = ps2.Profiles.Add(plane1)
4007: stepName = "profile3.Lines2d.AddBy2Points"
4008: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4009: stepName = "profile3.Lines2d.AddBy2Points"
4010: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4011: stepName = "profile3.Lines2d.AddBy2Points"
4012: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4013: stepName = "profile3.Lines2d.AddBy2Points"
4014: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4015: stepName = "profile3.Relations2d.AddKeypoint"
4016: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4017: stepName = "profile3.Relations2d.AddKeypoint"
4018: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4019: stepName = "profile3.Relations2d.AddKeypoint"
4020: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4021: stepName = "profile3.Relations2d.AddKeypoint"
4022: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4023: stepName = "profile3.Relations2d.AddFix"
4024: profile3.Relations2d.AddFix(line4)
4025: stepName = "profile3.Relations2d.AddFix"
4026: profile3.Relations2d.AddFix(line6)
4027: stepName = "profile3.Dimensions.Constraint"
4028: profile3.Dimensions.Constraint = False
4029: stepName = "profile3.Dimensions.AddLength"
4030: dimension8 = profile3.Dimensions.AddLength(line4)
4031: stepName = "profile3.Dimensions.AddLength"
4032: dimension9 = profile3.Dimensions.AddLength(line5)
4033: stepName = "profile3.End"
4034: validation10 = profile3.[End](12)
4035: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4036: stepName = "profile3.Visible"
4037: profile3.Visible = False
4038: stepName = "doc.SetGlobalParameter"
4039: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4040: stepName = "doc.SetGlobalParameter"
4041: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4042: stepName = "doc.SetGlobalParameter"
4043: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4044: stepName = "helpers.BodyVolume"
4045: volume11 = BodyVolume(doc)
4046: stepName = "doc.Models.AddBaseTab"
4047: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4048: stepName = "helpers.CheckFeature"
4049: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4050: stepName = "helpers.EdgeAt"
4051: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4052: stepName = "helpers.FlangeDiagnostic"
4053: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4054: stepName = "helpers.BodyVolume"
4055: volume15 = BodyVolume(doc)
4056: stepName = "model.MultiEdgeFlanges.Add"
4057: array86 = TypedArray("Object", New Object() {edge12})
4058: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeCenterOfEdge"), 0.05, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4059: stepName = "helpers.CheckFeature"
4060: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4061: stepName = "helpers.PartialFlange"
4062: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
4064: stepName = "helpers.BasePlane"
4065: plane1 = BasePlane(doc, "XY")
4066: stepName = "doc.ProfileSets.Add"
4067: ps2 = doc.ProfileSets.Add()
4068: stepName = "ps2.Profiles.Add"
4069: profile3 = ps2.Profiles.Add(plane1)
4070: stepName = "profile3.Lines2d.AddBy2Points"
4071: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4072: stepName = "profile3.Lines2d.AddBy2Points"
4073: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4074: stepName = "profile3.Lines2d.AddBy2Points"
4075: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4076: stepName = "profile3.Lines2d.AddBy2Points"
4077: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4078: stepName = "profile3.Relations2d.AddKeypoint"
4079: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4080: stepName = "profile3.Relations2d.AddKeypoint"
4081: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4082: stepName = "profile3.Relations2d.AddKeypoint"
4083: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4084: stepName = "profile3.Relations2d.AddKeypoint"
4085: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4086: stepName = "profile3.Relations2d.AddFix"
4087: profile3.Relations2d.AddFix(line4)
4088: stepName = "profile3.Relations2d.AddFix"
4089: profile3.Relations2d.AddFix(line6)
4090: stepName = "profile3.Dimensions.Constraint"
4091: profile3.Dimensions.Constraint = False
4092: stepName = "profile3.Dimensions.AddLength"
4093: dimension8 = profile3.Dimensions.AddLength(line4)
4094: stepName = "profile3.Dimensions.AddLength"
4095: dimension9 = profile3.Dimensions.AddLength(line5)
4096: stepName = "profile3.End"
4097: validation10 = profile3.[End](12)
4098: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4099: stepName = "profile3.Visible"
4100: profile3.Visible = False
4101: stepName = "doc.SetGlobalParameter"
4102: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4103: stepName = "doc.SetGlobalParameter"
4104: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4105: stepName = "doc.SetGlobalParameter"
4106: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4107: stepName = "helpers.BodyVolume"
4108: volume11 = BodyVolume(doc)
4109: stepName = "doc.Models.AddBaseTab"
4110: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4111: stepName = "helpers.CheckFeature"
4112: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4113: stepName = "helpers.EdgeAt"
4114: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4115: stepName = "helpers.OffsetWidth"
4116: span13 = OffsetWidth(edge12, 0.01, 0.03)
4117: stepName = "helpers.FlangeDiagnostic"
4118: diagnostic14 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4119: stepName = "helpers.BodyVolume"
4120: volume16 = BodyVolume(doc)
4121: stepName = "model.MultiEdgeFlanges.Add"
4122: array87 = TypedArray("Object", New Object() {edge12})
4123: flange15 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeCenterOfEdge"), span13, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4124: stepName = "helpers.CheckFeature"
4125: CheckFeature(doc, flange15, volume16, "add", "model.MultiEdgeFlanges.Add", False)
4126: stepName = "helpers.PartialFlange"
4127: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
4129: stepName = "helpers.BasePlane"
4130: plane1 = BasePlane(doc, "XY")
4131: stepName = "doc.ProfileSets.Add"
4132: ps2 = doc.ProfileSets.Add()
4133: stepName = "ps2.Profiles.Add"
4134: profile3 = ps2.Profiles.Add(plane1)
4135: stepName = "profile3.Lines2d.AddBy2Points"
4136: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4137: stepName = "profile3.Lines2d.AddBy2Points"
4138: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4139: stepName = "profile3.Lines2d.AddBy2Points"
4140: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4141: stepName = "profile3.Lines2d.AddBy2Points"
4142: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4143: stepName = "profile3.Relations2d.AddKeypoint"
4144: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4145: stepName = "profile3.Relations2d.AddKeypoint"
4146: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4147: stepName = "profile3.Relations2d.AddKeypoint"
4148: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4149: stepName = "profile3.Relations2d.AddKeypoint"
4150: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4151: stepName = "profile3.Relations2d.AddFix"
4152: profile3.Relations2d.AddFix(line4)
4153: stepName = "profile3.Relations2d.AddFix"
4154: profile3.Relations2d.AddFix(line6)
4155: stepName = "profile3.Dimensions.Constraint"
4156: profile3.Dimensions.Constraint = False
4157: stepName = "profile3.Dimensions.AddLength"
4158: dimension8 = profile3.Dimensions.AddLength(line4)
4159: stepName = "profile3.Dimensions.AddLength"
4160: dimension9 = profile3.Dimensions.AddLength(line5)
4161: stepName = "profile3.End"
4162: validation10 = profile3.[End](12)
4163: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4164: stepName = "profile3.Visible"
4165: profile3.Visible = False
4166: stepName = "doc.SetGlobalParameter"
4167: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4168: stepName = "doc.SetGlobalParameter"
4169: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4170: stepName = "doc.SetGlobalParameter"
4171: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4172: stepName = "helpers.BodyVolume"
4173: volume11 = BodyVolume(doc)
4174: stepName = "doc.Models.AddBaseTab"
4175: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4176: stepName = "helpers.CheckFeature"
4177: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4178: stepName = "helpers.EdgeAt"
4179: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4180: stepName = "helpers.FlangeDiagnostic"
4181: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4182: stepName = "helpers.BodyVolume"
4183: volume15 = BodyVolume(doc)
4184: stepName = "model.MultiEdgeFlanges.Add"
4185: array88 = TypedArray("Object", New Object() {edge12})
4186: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4187: stepName = "helpers.CheckFeature"
4188: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4189: stepName = "helpers.FlangeRelief"
4190: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
4192: stepName = "helpers.BasePlane"
4193: plane1 = BasePlane(doc, "XY")
4194: stepName = "doc.ProfileSets.Add"
4195: ps2 = doc.ProfileSets.Add()
4196: stepName = "ps2.Profiles.Add"
4197: profile3 = ps2.Profiles.Add(plane1)
4198: stepName = "profile3.Lines2d.AddBy2Points"
4199: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4200: stepName = "profile3.Lines2d.AddBy2Points"
4201: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4202: stepName = "profile3.Lines2d.AddBy2Points"
4203: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4204: stepName = "profile3.Lines2d.AddBy2Points"
4205: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4206: stepName = "profile3.Relations2d.AddKeypoint"
4207: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4208: stepName = "profile3.Relations2d.AddKeypoint"
4209: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4210: stepName = "profile3.Relations2d.AddKeypoint"
4211: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4212: stepName = "profile3.Relations2d.AddKeypoint"
4213: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4214: stepName = "profile3.Relations2d.AddFix"
4215: profile3.Relations2d.AddFix(line4)
4216: stepName = "profile3.Relations2d.AddFix"
4217: profile3.Relations2d.AddFix(line6)
4218: stepName = "profile3.Dimensions.Constraint"
4219: profile3.Dimensions.Constraint = False
4220: stepName = "profile3.Dimensions.AddLength"
4221: dimension8 = profile3.Dimensions.AddLength(line4)
4222: stepName = "profile3.Dimensions.AddLength"
4223: dimension9 = profile3.Dimensions.AddLength(line5)
4224: stepName = "profile3.End"
4225: validation10 = profile3.[End](12)
4226: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4227: stepName = "profile3.Visible"
4228: profile3.Visible = False
4229: stepName = "doc.SetGlobalParameter"
4230: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4231: stepName = "doc.SetGlobalParameter"
4232: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4233: stepName = "doc.SetGlobalParameter"
4234: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4235: stepName = "helpers.BodyVolume"
4236: volume11 = BodyVolume(doc)
4237: stepName = "doc.Models.AddBaseTab"
4238: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4239: stepName = "helpers.CheckFeature"
4240: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4241: stepName = "helpers.BodyVolume"
4242: volume12 = BodyVolume(doc)
4243: stepName = "helpers.MultiFlange"
4244: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4245: stepName = "helpers.CheckFeature"
4246: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
4248: stepName = "helpers.BasePlane"
4249: plane1 = BasePlane(doc, "XY")
4250: stepName = "doc.ProfileSets.Add"
4251: ps2 = doc.ProfileSets.Add()
4252: stepName = "ps2.Profiles.Add"
4253: profile3 = ps2.Profiles.Add(plane1)
4254: stepName = "profile3.Lines2d.AddBy2Points"
4255: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4256: stepName = "profile3.Lines2d.AddBy2Points"
4257: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4258: stepName = "profile3.Lines2d.AddBy2Points"
4259: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4260: stepName = "profile3.Lines2d.AddBy2Points"
4261: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4262: stepName = "profile3.Relations2d.AddKeypoint"
4263: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4264: stepName = "profile3.Relations2d.AddKeypoint"
4265: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4266: stepName = "profile3.Relations2d.AddKeypoint"
4267: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4268: stepName = "profile3.Relations2d.AddKeypoint"
4269: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4270: stepName = "profile3.Relations2d.AddFix"
4271: profile3.Relations2d.AddFix(line4)
4272: stepName = "profile3.Relations2d.AddFix"
4273: profile3.Relations2d.AddFix(line6)
4274: stepName = "profile3.Dimensions.Constraint"
4275: profile3.Dimensions.Constraint = False
4276: stepName = "profile3.Dimensions.AddLength"
4277: dimension8 = profile3.Dimensions.AddLength(line4)
4278: stepName = "profile3.Dimensions.AddLength"
4279: dimension9 = profile3.Dimensions.AddLength(line5)
4280: stepName = "profile3.End"
4281: validation10 = profile3.[End](12)
4282: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4283: stepName = "profile3.Visible"
4284: profile3.Visible = False
4285: stepName = "doc.SetGlobalParameter"
4286: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4287: stepName = "doc.SetGlobalParameter"
4288: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4289: stepName = "doc.SetGlobalParameter"
4290: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4291: stepName = "helpers.BodyVolume"
4292: volume11 = BodyVolume(doc)
4293: stepName = "doc.Models.AddBaseTab"
4294: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4295: stepName = "helpers.CheckFeature"
4296: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4297: stepName = "helpers.BodyVolume"
4298: volume12 = BodyVolume(doc)
4299: stepName = "helpers.MultiFlange"
4300: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4301: stepName = "helpers.CheckFeature"
4302: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
4304: stepName = "helpers.BasePlane"
4305: plane1 = BasePlane(doc, "XY")
4306: stepName = "doc.ProfileSets.Add"
4307: ps2 = doc.ProfileSets.Add()
4308: stepName = "ps2.Profiles.Add"
4309: profile3 = ps2.Profiles.Add(plane1)
4310: stepName = "profile3.Lines2d.AddBy2Points"
4311: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4312: stepName = "profile3.Lines2d.AddBy2Points"
4313: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4314: stepName = "profile3.Lines2d.AddBy2Points"
4315: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4316: stepName = "profile3.Lines2d.AddBy2Points"
4317: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4318: stepName = "profile3.Relations2d.AddKeypoint"
4319: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4320: stepName = "profile3.Relations2d.AddKeypoint"
4321: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4322: stepName = "profile3.Relations2d.AddKeypoint"
4323: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4324: stepName = "profile3.Relations2d.AddKeypoint"
4325: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4326: stepName = "profile3.Relations2d.AddFix"
4327: profile3.Relations2d.AddFix(line4)
4328: stepName = "profile3.Relations2d.AddFix"
4329: profile3.Relations2d.AddFix(line6)
4330: stepName = "profile3.Dimensions.Constraint"
4331: profile3.Dimensions.Constraint = False
4332: stepName = "profile3.Dimensions.AddLength"
4333: dimension8 = profile3.Dimensions.AddLength(line4)
4334: stepName = "profile3.Dimensions.AddLength"
4335: dimension9 = profile3.Dimensions.AddLength(line5)
4336: stepName = "profile3.End"
4337: validation10 = profile3.[End](12)
4338: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4339: stepName = "profile3.Visible"
4340: profile3.Visible = False
4341: stepName = "doc.SetGlobalParameter"
4342: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4343: stepName = "doc.SetGlobalParameter"
4344: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4345: stepName = "doc.SetGlobalParameter"
4346: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4347: stepName = "helpers.BodyVolume"
4348: volume11 = BodyVolume(doc)
4349: stepName = "doc.Models.AddBaseTab"
4350: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4351: stepName = "helpers.CheckFeature"
4352: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4353: stepName = "helpers.BodyVolume"
4354: volume12 = BodyVolume(doc)
4355: stepName = "helpers.MultiFlange"
4356: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4357: stepName = "helpers.CheckFeature"
4358: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
4360: stepName = "helpers.BasePlane"
4361: plane1 = BasePlane(doc, "XY")
4362: stepName = "doc.ProfileSets.Add"
4363: ps2 = doc.ProfileSets.Add()
4364: stepName = "ps2.Profiles.Add"
4365: profile3 = ps2.Profiles.Add(plane1)
4366: stepName = "profile3.Lines2d.AddBy2Points"
4367: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4368: stepName = "profile3.Lines2d.AddBy2Points"
4369: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4370: stepName = "profile3.Lines2d.AddBy2Points"
4371: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4372: stepName = "profile3.Lines2d.AddBy2Points"
4373: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4374: stepName = "profile3.Relations2d.AddKeypoint"
4375: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4376: stepName = "profile3.Relations2d.AddKeypoint"
4377: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4378: stepName = "profile3.Relations2d.AddKeypoint"
4379: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4380: stepName = "profile3.Relations2d.AddKeypoint"
4381: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4382: stepName = "profile3.Relations2d.AddFix"
4383: profile3.Relations2d.AddFix(line4)
4384: stepName = "profile3.Relations2d.AddFix"
4385: profile3.Relations2d.AddFix(line6)
4386: stepName = "profile3.Dimensions.Constraint"
4387: profile3.Dimensions.Constraint = False
4388: stepName = "profile3.Dimensions.AddLength"
4389: dimension8 = profile3.Dimensions.AddLength(line4)
4390: stepName = "profile3.Dimensions.AddLength"
4391: dimension9 = profile3.Dimensions.AddLength(line5)
4392: stepName = "profile3.End"
4393: validation10 = profile3.[End](12)
4394: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4395: stepName = "profile3.Visible"
4396: profile3.Visible = False
4397: stepName = "doc.SetGlobalParameter"
4398: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4399: stepName = "doc.SetGlobalParameter"
4400: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4401: stepName = "doc.SetGlobalParameter"
4402: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4403: stepName = "helpers.BodyVolume"
4404: volume11 = BodyVolume(doc)
4405: stepName = "doc.Models.AddBaseTab"
4406: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4407: stepName = "helpers.CheckFeature"
4408: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4409: stepName = "helpers.BodyVolume"
4410: volume12 = BodyVolume(doc)
4411: stepName = "helpers.MultiFlange"
4412: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4413: stepName = "helpers.CheckFeature"
4414: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
4416: stepName = "helpers.BasePlane"
4417: plane1 = BasePlane(doc, "XY")
4418: stepName = "doc.ProfileSets.Add"
4419: ps2 = doc.ProfileSets.Add()
4420: stepName = "ps2.Profiles.Add"
4421: profile3 = ps2.Profiles.Add(plane1)
4422: stepName = "profile3.Lines2d.AddBy2Points"
4423: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4424: stepName = "profile3.Lines2d.AddBy2Points"
4425: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4426: stepName = "profile3.Lines2d.AddBy2Points"
4427: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4428: stepName = "profile3.Lines2d.AddBy2Points"
4429: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4430: stepName = "profile3.Relations2d.AddKeypoint"
4431: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4432: stepName = "profile3.Relations2d.AddKeypoint"
4433: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4434: stepName = "profile3.Relations2d.AddKeypoint"
4435: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4436: stepName = "profile3.Relations2d.AddKeypoint"
4437: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4438: stepName = "profile3.Relations2d.AddFix"
4439: profile3.Relations2d.AddFix(line4)
4440: stepName = "profile3.Relations2d.AddFix"
4441: profile3.Relations2d.AddFix(line6)
4442: stepName = "profile3.Dimensions.Constraint"
4443: profile3.Dimensions.Constraint = False
4444: stepName = "profile3.Dimensions.AddLength"
4445: dimension8 = profile3.Dimensions.AddLength(line4)
4446: stepName = "profile3.Dimensions.AddLength"
4447: dimension9 = profile3.Dimensions.AddLength(line5)
4448: stepName = "profile3.End"
4449: validation10 = profile3.[End](12)
4450: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4451: stepName = "profile3.Visible"
4452: profile3.Visible = False
4453: stepName = "doc.SetGlobalParameter"
4454: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4455: stepName = "doc.SetGlobalParameter"
4456: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4457: stepName = "doc.SetGlobalParameter"
4458: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4459: stepName = "helpers.BodyVolume"
4460: volume11 = BodyVolume(doc)
4461: stepName = "doc.Models.AddBaseTab"
4462: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4463: stepName = "helpers.CheckFeature"
4464: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4465: stepName = "helpers.BodyVolume"
4466: volume12 = BodyVolume(doc)
4467: stepName = "helpers.MultiFlange"
4468: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
4469: stepName = "helpers.CheckFeature"
4470: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
4472: stepName = "helpers.BasePlane"
4473: plane1 = BasePlane(doc, "XY")
4474: stepName = "doc.ProfileSets.Add"
4475: ps2 = doc.ProfileSets.Add()
4476: stepName = "ps2.Profiles.Add"
4477: profile3 = ps2.Profiles.Add(plane1)
4478: stepName = "profile3.Lines2d.AddBy2Points"
4479: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4480: stepName = "profile3.Lines2d.AddBy2Points"
4481: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4482: stepName = "profile3.Lines2d.AddBy2Points"
4483: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4484: stepName = "profile3.Lines2d.AddBy2Points"
4485: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4486: stepName = "profile3.Relations2d.AddKeypoint"
4487: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4488: stepName = "profile3.Relations2d.AddKeypoint"
4489: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4490: stepName = "profile3.Relations2d.AddKeypoint"
4491: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4492: stepName = "profile3.Relations2d.AddKeypoint"
4493: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4494: stepName = "profile3.Relations2d.AddFix"
4495: profile3.Relations2d.AddFix(line4)
4496: stepName = "profile3.Relations2d.AddFix"
4497: profile3.Relations2d.AddFix(line6)
4498: stepName = "profile3.Dimensions.Constraint"
4499: profile3.Dimensions.Constraint = False
4500: stepName = "profile3.Dimensions.AddLength"
4501: dimension8 = profile3.Dimensions.AddLength(line4)
4502: stepName = "profile3.Dimensions.AddLength"
4503: dimension9 = profile3.Dimensions.AddLength(line5)
4504: stepName = "profile3.End"
4505: validation10 = profile3.[End](12)
4506: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4507: stepName = "profile3.Visible"
4508: profile3.Visible = False
4509: stepName = "doc.SetGlobalParameter"
4510: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4511: stepName = "doc.SetGlobalParameter"
4512: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4513: stepName = "doc.SetGlobalParameter"
4514: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4515: stepName = "helpers.BodyVolume"
4516: volume11 = BodyVolume(doc)
4517: stepName = "doc.Models.AddBaseTab"
4518: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4519: stepName = "helpers.CheckFeature"
4520: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4521: stepName = "helpers.EdgeAt"
4522: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4523: stepName = "helpers.FlangeDiagnostic"
4524: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4525: stepName = "helpers.BodyVolume"
4526: volume15 = BodyVolume(doc)
4527: stepName = "model.MultiEdgeFlanges.Add"
4528: array89 = TypedArray("Object", New Object() {edge12})
4529: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4530: stepName = "helpers.CheckFeature"
4531: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4532: stepName = "helpers.BodyVolume"
4533: volume16 = BodyVolume(doc)
4534: stepName = "helpers.MakeHem"
4535: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
4536: stepName = "helpers.CheckFeature"
4537: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
4539: stepName = "helpers.BasePlane"
4540: plane1 = BasePlane(doc, "XY")
4541: stepName = "doc.ProfileSets.Add"
4542: ps2 = doc.ProfileSets.Add()
4543: stepName = "ps2.Profiles.Add"
4544: profile3 = ps2.Profiles.Add(plane1)
4545: stepName = "profile3.Lines2d.AddBy2Points"
4546: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4547: stepName = "profile3.Lines2d.AddBy2Points"
4548: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4549: stepName = "profile3.Lines2d.AddBy2Points"
4550: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4551: stepName = "profile3.Lines2d.AddBy2Points"
4552: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4553: stepName = "profile3.Relations2d.AddKeypoint"
4554: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4555: stepName = "profile3.Relations2d.AddKeypoint"
4556: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4557: stepName = "profile3.Relations2d.AddKeypoint"
4558: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4559: stepName = "profile3.Relations2d.AddKeypoint"
4560: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4561: stepName = "profile3.Relations2d.AddFix"
4562: profile3.Relations2d.AddFix(line4)
4563: stepName = "profile3.Relations2d.AddFix"
4564: profile3.Relations2d.AddFix(line6)
4565: stepName = "profile3.Dimensions.Constraint"
4566: profile3.Dimensions.Constraint = False
4567: stepName = "profile3.Dimensions.AddLength"
4568: dimension8 = profile3.Dimensions.AddLength(line4)
4569: stepName = "profile3.Dimensions.AddLength"
4570: dimension9 = profile3.Dimensions.AddLength(line5)
4571: stepName = "profile3.End"
4572: validation10 = profile3.[End](12)
4573: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4574: stepName = "profile3.Visible"
4575: profile3.Visible = False
4576: stepName = "doc.SetGlobalParameter"
4577: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4578: stepName = "doc.SetGlobalParameter"
4579: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4580: stepName = "doc.SetGlobalParameter"
4581: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4582: stepName = "helpers.BodyVolume"
4583: volume11 = BodyVolume(doc)
4584: stepName = "doc.Models.AddBaseTab"
4585: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4586: stepName = "helpers.CheckFeature"
4587: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4588: stepName = "helpers.EdgeAt"
4589: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4590: stepName = "helpers.FlangeDiagnostic"
4591: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4592: stepName = "helpers.BodyVolume"
4593: volume15 = BodyVolume(doc)
4594: stepName = "model.MultiEdgeFlanges.Add"
4595: array90 = TypedArray("Object", New Object() {edge12})
4596: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4597: stepName = "helpers.CheckFeature"
4598: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4599: stepName = "helpers.BodyVolume"
4600: volume16 = BodyVolume(doc)
4601: stepName = "helpers.MakeHem"
4602: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
4603: stepName = "helpers.CheckFeature"
4604: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
4606: stepName = "helpers.BasePlane"
4607: plane1 = BasePlane(doc, "XY")
4608: stepName = "doc.ProfileSets.Add"
4609: ps2 = doc.ProfileSets.Add()
4610: stepName = "ps2.Profiles.Add"
4611: profile3 = ps2.Profiles.Add(plane1)
4612: stepName = "profile3.Lines2d.AddBy2Points"
4613: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4614: stepName = "profile3.Lines2d.AddBy2Points"
4615: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4616: stepName = "profile3.Lines2d.AddBy2Points"
4617: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4618: stepName = "profile3.Lines2d.AddBy2Points"
4619: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4620: stepName = "profile3.Relations2d.AddKeypoint"
4621: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4622: stepName = "profile3.Relations2d.AddKeypoint"
4623: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4624: stepName = "profile3.Relations2d.AddKeypoint"
4625: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4626: stepName = "profile3.Relations2d.AddKeypoint"
4627: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4628: stepName = "profile3.Relations2d.AddFix"
4629: profile3.Relations2d.AddFix(line4)
4630: stepName = "profile3.Relations2d.AddFix"
4631: profile3.Relations2d.AddFix(line6)
4632: stepName = "profile3.Dimensions.Constraint"
4633: profile3.Dimensions.Constraint = False
4634: stepName = "profile3.Dimensions.AddLength"
4635: dimension8 = profile3.Dimensions.AddLength(line4)
4636: stepName = "profile3.Dimensions.AddLength"
4637: dimension9 = profile3.Dimensions.AddLength(line5)
4638: stepName = "profile3.End"
4639: validation10 = profile3.[End](12)
4640: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4641: stepName = "profile3.Visible"
4642: profile3.Visible = False
4643: stepName = "doc.SetGlobalParameter"
4644: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4645: stepName = "doc.SetGlobalParameter"
4646: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4647: stepName = "doc.SetGlobalParameter"
4648: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4649: stepName = "helpers.BodyVolume"
4650: volume11 = BodyVolume(doc)
4651: stepName = "doc.Models.AddBaseTab"
4652: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4653: stepName = "helpers.CheckFeature"
4654: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4655: stepName = "helpers.EdgeAt"
4656: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4657: stepName = "helpers.FlangeDiagnostic"
4658: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4659: stepName = "helpers.BodyVolume"
4660: volume15 = BodyVolume(doc)
4661: stepName = "model.MultiEdgeFlanges.Add"
4662: array91 = TypedArray("Object", New Object() {edge12})
4663: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4664: stepName = "helpers.CheckFeature"
4665: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4666: stepName = "helpers.BodyVolume"
4667: volume16 = BodyVolume(doc)
4668: stepName = "helpers.MakeHem"
4669: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
4670: stepName = "helpers.CheckFeature"
4671: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
4673: stepName = "helpers.BasePlane"
4674: plane1 = BasePlane(doc, "XY")
4675: stepName = "doc.ProfileSets.Add"
4676: ps2 = doc.ProfileSets.Add()
4677: stepName = "ps2.Profiles.Add"
4678: profile3 = ps2.Profiles.Add(plane1)
4679: stepName = "profile3.Lines2d.AddBy2Points"
4680: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4681: stepName = "profile3.Lines2d.AddBy2Points"
4682: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4683: stepName = "profile3.Lines2d.AddBy2Points"
4684: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4685: stepName = "profile3.Lines2d.AddBy2Points"
4686: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4687: stepName = "profile3.Relations2d.AddKeypoint"
4688: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4689: stepName = "profile3.Relations2d.AddKeypoint"
4690: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4691: stepName = "profile3.Relations2d.AddKeypoint"
4692: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4693: stepName = "profile3.Relations2d.AddKeypoint"
4694: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4695: stepName = "profile3.Relations2d.AddFix"
4696: profile3.Relations2d.AddFix(line4)
4697: stepName = "profile3.Relations2d.AddFix"
4698: profile3.Relations2d.AddFix(line6)
4699: stepName = "profile3.Dimensions.Constraint"
4700: profile3.Dimensions.Constraint = False
4701: stepName = "profile3.Dimensions.AddLength"
4702: dimension8 = profile3.Dimensions.AddLength(line4)
4703: stepName = "profile3.Dimensions.AddLength"
4704: dimension9 = profile3.Dimensions.AddLength(line5)
4705: stepName = "profile3.End"
4706: validation10 = profile3.[End](12)
4707: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4708: stepName = "profile3.Visible"
4709: profile3.Visible = False
4710: stepName = "doc.SetGlobalParameter"
4711: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4712: stepName = "doc.SetGlobalParameter"
4713: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4714: stepName = "doc.SetGlobalParameter"
4715: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4716: stepName = "helpers.BodyVolume"
4717: volume11 = BodyVolume(doc)
4718: stepName = "doc.Models.AddBaseTab"
4719: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4720: stepName = "helpers.CheckFeature"
4721: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4722: stepName = "helpers.EdgeAt"
4723: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4724: stepName = "helpers.FlangeDiagnostic"
4725: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4726: stepName = "helpers.BodyVolume"
4727: volume15 = BodyVolume(doc)
4728: stepName = "model.MultiEdgeFlanges.Add"
4729: array92 = TypedArray("Object", New Object() {edge12})
4730: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4731: stepName = "helpers.CheckFeature"
4732: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4733: stepName = "helpers.BodyVolume"
4734: volume16 = BodyVolume(doc)
4735: stepName = "helpers.MakeHem"
4736: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
4737: stepName = "helpers.CheckFeature"
4738: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
4740: stepName = "helpers.BasePlane"
4741: plane1 = BasePlane(doc, "XY")
4742: stepName = "doc.ProfileSets.Add"
4743: ps2 = doc.ProfileSets.Add()
4744: stepName = "ps2.Profiles.Add"
4745: profile3 = ps2.Profiles.Add(plane1)
4746: stepName = "profile3.Lines2d.AddBy2Points"
4747: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4748: stepName = "profile3.Lines2d.AddBy2Points"
4749: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4750: stepName = "profile3.Lines2d.AddBy2Points"
4751: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4752: stepName = "profile3.Lines2d.AddBy2Points"
4753: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4754: stepName = "profile3.Relations2d.AddKeypoint"
4755: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4756: stepName = "profile3.Relations2d.AddKeypoint"
4757: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4758: stepName = "profile3.Relations2d.AddKeypoint"
4759: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4760: stepName = "profile3.Relations2d.AddKeypoint"
4761: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4762: stepName = "profile3.Relations2d.AddFix"
4763: profile3.Relations2d.AddFix(line4)
4764: stepName = "profile3.Relations2d.AddFix"
4765: profile3.Relations2d.AddFix(line6)
4766: stepName = "profile3.Dimensions.Constraint"
4767: profile3.Dimensions.Constraint = False
4768: stepName = "profile3.Dimensions.AddLength"
4769: dimension8 = profile3.Dimensions.AddLength(line4)
4770: stepName = "profile3.Dimensions.AddLength"
4771: dimension9 = profile3.Dimensions.AddLength(line5)
4772: stepName = "profile3.End"
4773: validation10 = profile3.[End](12)
4774: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4775: stepName = "profile3.Visible"
4776: profile3.Visible = False
4777: stepName = "doc.SetGlobalParameter"
4778: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4779: stepName = "doc.SetGlobalParameter"
4780: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4781: stepName = "doc.SetGlobalParameter"
4782: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4783: stepName = "helpers.BodyVolume"
4784: volume11 = BodyVolume(doc)
4785: stepName = "doc.Models.AddBaseTab"
4786: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4787: stepName = "helpers.CheckFeature"
4788: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4789: stepName = "helpers.EdgeAt"
4790: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4791: stepName = "helpers.FlangeDiagnostic"
4792: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4793: stepName = "helpers.BodyVolume"
4794: volume15 = BodyVolume(doc)
4795: stepName = "model.MultiEdgeFlanges.Add"
4796: array93 = TypedArray("Object", New Object() {edge12})
4797: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4798: stepName = "helpers.CheckFeature"
4799: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4800: stepName = "helpers.BodyVolume"
4801: volume16 = BodyVolume(doc)
4802: stepName = "helpers.MakeHem"
4803: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
4804: stepName = "helpers.CheckFeature"
4805: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
4807: stepName = "helpers.BasePlane"
4808: plane1 = BasePlane(doc, "XY")
4809: stepName = "doc.ProfileSets.Add"
4810: ps2 = doc.ProfileSets.Add()
4811: stepName = "ps2.Profiles.Add"
4812: profile3 = ps2.Profiles.Add(plane1)
4813: stepName = "profile3.Lines2d.AddBy2Points"
4814: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4815: stepName = "profile3.Lines2d.AddBy2Points"
4816: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4817: stepName = "profile3.Lines2d.AddBy2Points"
4818: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4819: stepName = "profile3.Lines2d.AddBy2Points"
4820: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4821: stepName = "profile3.Relations2d.AddKeypoint"
4822: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4823: stepName = "profile3.Relations2d.AddKeypoint"
4824: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4825: stepName = "profile3.Relations2d.AddKeypoint"
4826: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4827: stepName = "profile3.Relations2d.AddKeypoint"
4828: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4829: stepName = "profile3.Relations2d.AddFix"
4830: profile3.Relations2d.AddFix(line4)
4831: stepName = "profile3.Relations2d.AddFix"
4832: profile3.Relations2d.AddFix(line6)
4833: stepName = "profile3.Dimensions.Constraint"
4834: profile3.Dimensions.Constraint = False
4835: stepName = "profile3.Dimensions.AddLength"
4836: dimension8 = profile3.Dimensions.AddLength(line4)
4837: stepName = "profile3.Dimensions.AddLength"
4838: dimension9 = profile3.Dimensions.AddLength(line5)
4839: stepName = "profile3.End"
4840: validation10 = profile3.[End](12)
4841: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4842: stepName = "profile3.Visible"
4843: profile3.Visible = False
4844: stepName = "doc.SetGlobalParameter"
4845: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4846: stepName = "doc.SetGlobalParameter"
4847: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4848: stepName = "doc.SetGlobalParameter"
4849: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4850: stepName = "helpers.BodyVolume"
4851: volume11 = BodyVolume(doc)
4852: stepName = "doc.Models.AddBaseTab"
4853: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4854: stepName = "helpers.CheckFeature"
4855: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4856: stepName = "helpers.EdgeAt"
4857: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4858: stepName = "helpers.FlangeDiagnostic"
4859: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4860: stepName = "helpers.BodyVolume"
4861: volume15 = BodyVolume(doc)
4862: stepName = "model.MultiEdgeFlanges.Add"
4863: array94 = TypedArray("Object", New Object() {edge12})
4864: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4865: stepName = "helpers.CheckFeature"
4866: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4867: stepName = "helpers.BodyVolume"
4868: volume16 = BodyVolume(doc)
4869: stepName = "helpers.MakeHem"
4870: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
4871: stepName = "helpers.CheckFeature"
4872: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
4874: stepName = "helpers.BasePlane"
4875: plane1 = BasePlane(doc, "XY")
4876: stepName = "doc.ProfileSets.Add"
4877: ps2 = doc.ProfileSets.Add()
4878: stepName = "ps2.Profiles.Add"
4879: profile3 = ps2.Profiles.Add(plane1)
4880: stepName = "profile3.Lines2d.AddBy2Points"
4881: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4882: stepName = "profile3.Lines2d.AddBy2Points"
4883: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4884: stepName = "profile3.Lines2d.AddBy2Points"
4885: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4886: stepName = "profile3.Lines2d.AddBy2Points"
4887: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4888: stepName = "profile3.Relations2d.AddKeypoint"
4889: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4890: stepName = "profile3.Relations2d.AddKeypoint"
4891: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4892: stepName = "profile3.Relations2d.AddKeypoint"
4893: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4894: stepName = "profile3.Relations2d.AddKeypoint"
4895: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4896: stepName = "profile3.Relations2d.AddFix"
4897: profile3.Relations2d.AddFix(line4)
4898: stepName = "profile3.Relations2d.AddFix"
4899: profile3.Relations2d.AddFix(line6)
4900: stepName = "profile3.Dimensions.Constraint"
4901: profile3.Dimensions.Constraint = False
4902: stepName = "profile3.Dimensions.AddLength"
4903: dimension8 = profile3.Dimensions.AddLength(line4)
4904: stepName = "profile3.Dimensions.AddLength"
4905: dimension9 = profile3.Dimensions.AddLength(line5)
4906: stepName = "profile3.End"
4907: validation10 = profile3.[End](12)
4908: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4909: stepName = "profile3.Visible"
4910: profile3.Visible = False
4911: stepName = "doc.SetGlobalParameter"
4912: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4913: stepName = "doc.SetGlobalParameter"
4914: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4915: stepName = "doc.SetGlobalParameter"
4916: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4917: stepName = "helpers.BodyVolume"
4918: volume11 = BodyVolume(doc)
4919: stepName = "doc.Models.AddBaseTab"
4920: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4921: stepName = "helpers.CheckFeature"
4922: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4923: stepName = "helpers.EdgeAt"
4924: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4925: stepName = "helpers.FlangeDiagnostic"
4926: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4927: stepName = "helpers.BodyVolume"
4928: volume15 = BodyVolume(doc)
4929: stepName = "model.MultiEdgeFlanges.Add"
4930: array95 = TypedArray("Object", New Object() {edge12})
4931: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4932: stepName = "helpers.CheckFeature"
4933: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4934: stepName = "helpers.BodyVolume"
4935: volume16 = BodyVolume(doc)
4936: stepName = "helpers.MakeHem"
4937: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
4938: stepName = "helpers.CheckFeature"
4939: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
4941: stepName = "helpers.BasePlane"
4942: plane1 = BasePlane(doc, "XY")
4943: stepName = "doc.ProfileSets.Add"
4944: ps2 = doc.ProfileSets.Add()
4945: stepName = "ps2.Profiles.Add"
4946: profile3 = ps2.Profiles.Add(plane1)
4947: stepName = "profile3.Lines2d.AddBy2Points"
4948: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4949: stepName = "profile3.Lines2d.AddBy2Points"
4950: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4951: stepName = "profile3.Lines2d.AddBy2Points"
4952: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4953: stepName = "profile3.Lines2d.AddBy2Points"
4954: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4955: stepName = "profile3.Relations2d.AddKeypoint"
4956: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4957: stepName = "profile3.Relations2d.AddKeypoint"
4958: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4959: stepName = "profile3.Relations2d.AddKeypoint"
4960: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4961: stepName = "profile3.Relations2d.AddKeypoint"
4962: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4963: stepName = "profile3.Relations2d.AddFix"
4964: profile3.Relations2d.AddFix(line4)
4965: stepName = "profile3.Relations2d.AddFix"
4966: profile3.Relations2d.AddFix(line6)
4967: stepName = "profile3.Dimensions.Constraint"
4968: profile3.Dimensions.Constraint = False
4969: stepName = "profile3.Dimensions.AddLength"
4970: dimension8 = profile3.Dimensions.AddLength(line4)
4971: stepName = "profile3.Dimensions.AddLength"
4972: dimension9 = profile3.Dimensions.AddLength(line5)
4973: stepName = "profile3.End"
4974: validation10 = profile3.[End](12)
4975: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4976: stepName = "profile3.Visible"
4977: profile3.Visible = False
4978: stepName = "doc.SetGlobalParameter"
4979: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4980: stepName = "doc.SetGlobalParameter"
4981: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4982: stepName = "doc.SetGlobalParameter"
4983: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4984: stepName = "helpers.BodyVolume"
4985: volume11 = BodyVolume(doc)
4986: stepName = "doc.Models.AddBaseTab"
4987: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4988: stepName = "helpers.CheckFeature"
4989: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4990: stepName = "helpers.BodyVolume"
4991: volume12 = BodyVolume(doc)
4992: stepName = "helpers.MultiFlange"
4993: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4994: stepName = "helpers.CheckFeature"
4995: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
4996: stepName = "helpers.MakeFlatPattern"
4997: MakeFlatPattern(doc, model)
            Case "S06a"
4999: stepName = "helpers.BasePlane"
5000: plane1 = BasePlane(doc, "XY")
5001: stepName = "doc.ProfileSets.Add"
5002: ps2 = doc.ProfileSets.Add()
5003: stepName = "ps2.Profiles.Add"
5004: profile3 = ps2.Profiles.Add(plane1)
5005: stepName = "profile3.Lines2d.AddBy2Points"
5006: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5007: stepName = "profile3.Lines2d.AddBy2Points"
5008: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5009: stepName = "profile3.Lines2d.AddBy2Points"
5010: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5011: stepName = "profile3.Lines2d.AddBy2Points"
5012: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5013: stepName = "profile3.Relations2d.AddKeypoint"
5014: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5015: stepName = "profile3.Relations2d.AddKeypoint"
5016: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5017: stepName = "profile3.Relations2d.AddKeypoint"
5018: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5019: stepName = "profile3.Relations2d.AddKeypoint"
5020: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5021: stepName = "profile3.Relations2d.AddFix"
5022: profile3.Relations2d.AddFix(line4)
5023: stepName = "profile3.Relations2d.AddFix"
5024: profile3.Relations2d.AddFix(line6)
5025: stepName = "profile3.Dimensions.Constraint"
5026: profile3.Dimensions.Constraint = False
5027: stepName = "profile3.Dimensions.AddLength"
5028: dimension8 = profile3.Dimensions.AddLength(line4)
5029: stepName = "profile3.Dimensions.AddLength"
5030: dimension9 = profile3.Dimensions.AddLength(line5)
5031: stepName = "profile3.End"
5032: validation10 = profile3.[End](12)
5033: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5034: stepName = "profile3.Visible"
5035: profile3.Visible = False
5036: stepName = "doc.SetGlobalParameter"
5037: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5038: stepName = "doc.SetGlobalParameter"
5039: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5040: stepName = "doc.SetGlobalParameter"
5041: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5042: stepName = "helpers.BodyVolume"
5043: volume11 = BodyVolume(doc)
5044: stepName = "doc.Models.AddBaseTab"
5045: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5046: stepName = "helpers.CheckFeature"
5047: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5048: stepName = "helpers.EdgeAt"
5049: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5050: stepName = "helpers.FlangeDiagnostic"
5051: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5052: stepName = "helpers.BodyVolume"
5053: volume15 = BodyVolume(doc)
5054: stepName = "model.MultiEdgeFlanges.Add"
5055: array96 = TypedArray("Object", New Object() {edge12})
5056: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5057: stepName = "helpers.CheckFeature"
5058: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5059: stepName = "helpers.FlangeRelief"
5060: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
5062: stepName = "helpers.BasePlane"
5063: plane1 = BasePlane(doc, "XY")
5064: stepName = "doc.ProfileSets.Add"
5065: ps2 = doc.ProfileSets.Add()
5066: stepName = "ps2.Profiles.Add"
5067: profile3 = ps2.Profiles.Add(plane1)
5068: stepName = "profile3.Lines2d.AddBy2Points"
5069: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5070: stepName = "profile3.Lines2d.AddBy2Points"
5071: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5072: stepName = "profile3.Lines2d.AddBy2Points"
5073: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5074: stepName = "profile3.Lines2d.AddBy2Points"
5075: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5076: stepName = "profile3.Relations2d.AddKeypoint"
5077: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5078: stepName = "profile3.Relations2d.AddKeypoint"
5079: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5080: stepName = "profile3.Relations2d.AddKeypoint"
5081: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5082: stepName = "profile3.Relations2d.AddKeypoint"
5083: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5084: stepName = "profile3.Relations2d.AddFix"
5085: profile3.Relations2d.AddFix(line4)
5086: stepName = "profile3.Relations2d.AddFix"
5087: profile3.Relations2d.AddFix(line6)
5088: stepName = "profile3.Dimensions.Constraint"
5089: profile3.Dimensions.Constraint = False
5090: stepName = "profile3.Dimensions.AddLength"
5091: dimension8 = profile3.Dimensions.AddLength(line4)
5092: stepName = "profile3.Dimensions.AddLength"
5093: dimension9 = profile3.Dimensions.AddLength(line5)
5094: stepName = "profile3.End"
5095: validation10 = profile3.[End](12)
5096: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5097: stepName = "profile3.Visible"
5098: profile3.Visible = False
5099: stepName = "doc.SetGlobalParameter"
5100: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5101: stepName = "doc.SetGlobalParameter"
5102: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5103: stepName = "doc.SetGlobalParameter"
5104: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5105: stepName = "helpers.BodyVolume"
5106: volume11 = BodyVolume(doc)
5107: stepName = "doc.Models.AddBaseTab"
5108: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5109: stepName = "helpers.CheckFeature"
5110: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5111: stepName = "helpers.EdgeAt"
5112: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5113: stepName = "helpers.FlangeDiagnostic"
5114: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5115: stepName = "helpers.BodyVolume"
5116: volume15 = BodyVolume(doc)
5117: stepName = "model.MultiEdgeFlanges.Add"
5118: array97 = TypedArray("Object", New Object() {edge12})
5119: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5120: stepName = "helpers.CheckFeature"
5121: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5122: stepName = "helpers.FlangeRelief"
5123: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
5125: stepName = "helpers.BasePlane"
5126: plane1 = BasePlane(doc, "XY")
5127: stepName = "doc.ProfileSets.Add"
5128: ps2 = doc.ProfileSets.Add()
5129: stepName = "ps2.Profiles.Add"
5130: profile3 = ps2.Profiles.Add(plane1)
5131: stepName = "profile3.Lines2d.AddBy2Points"
5132: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5133: stepName = "profile3.Lines2d.AddBy2Points"
5134: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5135: stepName = "profile3.Lines2d.AddBy2Points"
5136: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5137: stepName = "profile3.Lines2d.AddBy2Points"
5138: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5139: stepName = "profile3.Relations2d.AddKeypoint"
5140: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5141: stepName = "profile3.Relations2d.AddKeypoint"
5142: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5143: stepName = "profile3.Relations2d.AddKeypoint"
5144: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5145: stepName = "profile3.Relations2d.AddKeypoint"
5146: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5147: stepName = "profile3.Relations2d.AddFix"
5148: profile3.Relations2d.AddFix(line4)
5149: stepName = "profile3.Relations2d.AddFix"
5150: profile3.Relations2d.AddFix(line6)
5151: stepName = "profile3.Dimensions.Constraint"
5152: profile3.Dimensions.Constraint = False
5153: stepName = "profile3.Dimensions.AddLength"
5154: dimension8 = profile3.Dimensions.AddLength(line4)
5155: stepName = "profile3.Dimensions.AddLength"
5156: dimension9 = profile3.Dimensions.AddLength(line5)
5157: stepName = "profile3.End"
5158: validation10 = profile3.[End](12)
5159: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5160: stepName = "profile3.Visible"
5161: profile3.Visible = False
5162: stepName = "doc.SetGlobalParameter"
5163: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5164: stepName = "doc.SetGlobalParameter"
5165: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5166: stepName = "doc.SetGlobalParameter"
5167: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5168: stepName = "helpers.BodyVolume"
5169: volume11 = BodyVolume(doc)
5170: stepName = "doc.Models.AddBaseTab"
5171: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5172: stepName = "helpers.CheckFeature"
5173: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5174: stepName = "helpers.EdgeAt"
5175: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5176: stepName = "helpers.FlangeDiagnostic"
5177: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5178: stepName = "helpers.BodyVolume"
5179: volume15 = BodyVolume(doc)
5180: stepName = "model.MultiEdgeFlanges.Add"
5181: array98 = TypedArray("Object", New Object() {edge12})
5182: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5183: stepName = "helpers.CheckFeature"
5184: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5185: stepName = "helpers.FlangeRelief"
5186: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
5188: stepName = "helpers.BasePlane"
5189: plane1 = BasePlane(doc, "XY")
5190: stepName = "doc.ProfileSets.Add"
5191: ps2 = doc.ProfileSets.Add()
5192: stepName = "ps2.Profiles.Add"
5193: profile3 = ps2.Profiles.Add(plane1)
5194: stepName = "profile3.Lines2d.AddBy2Points"
5195: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5196: stepName = "profile3.Lines2d.AddBy2Points"
5197: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5198: stepName = "profile3.Lines2d.AddBy2Points"
5199: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5200: stepName = "profile3.Lines2d.AddBy2Points"
5201: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5202: stepName = "profile3.Relations2d.AddKeypoint"
5203: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5204: stepName = "profile3.Relations2d.AddKeypoint"
5205: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5206: stepName = "profile3.Relations2d.AddKeypoint"
5207: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5208: stepName = "profile3.Relations2d.AddKeypoint"
5209: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5210: stepName = "profile3.Relations2d.AddFix"
5211: profile3.Relations2d.AddFix(line4)
5212: stepName = "profile3.Relations2d.AddFix"
5213: profile3.Relations2d.AddFix(line6)
5214: stepName = "profile3.Dimensions.Constraint"
5215: profile3.Dimensions.Constraint = False
5216: stepName = "profile3.Dimensions.AddLength"
5217: dimension8 = profile3.Dimensions.AddLength(line4)
5218: stepName = "profile3.Dimensions.AddLength"
5219: dimension9 = profile3.Dimensions.AddLength(line5)
5220: stepName = "profile3.End"
5221: validation10 = profile3.[End](12)
5222: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5223: stepName = "profile3.Visible"
5224: profile3.Visible = False
5225: stepName = "doc.SetGlobalParameter"
5226: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5227: stepName = "doc.SetGlobalParameter"
5228: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5229: stepName = "doc.SetGlobalParameter"
5230: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5231: stepName = "helpers.BodyVolume"
5232: volume11 = BodyVolume(doc)
5233: stepName = "doc.Models.AddBaseTab"
5234: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5235: stepName = "helpers.CheckFeature"
5236: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5237: stepName = "helpers.EdgeAt"
5238: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5239: stepName = "helpers.FlangeDiagnostic"
5240: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5241: stepName = "helpers.BodyVolume"
5242: volume15 = BodyVolume(doc)
5243: stepName = "model.MultiEdgeFlanges.Add"
5244: array99 = TypedArray("Object", New Object() {edge12})
5245: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5246: stepName = "helpers.CheckFeature"
5247: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5248: stepName = "helpers.FlangeRelief"
5249: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
5251: stepName = "helpers.BasePlane"
5252: plane1 = BasePlane(doc, "XY")
5253: stepName = "doc.ProfileSets.Add"
5254: ps2 = doc.ProfileSets.Add()
5255: stepName = "ps2.Profiles.Add"
5256: profile3 = ps2.Profiles.Add(plane1)
5257: stepName = "profile3.Lines2d.AddBy2Points"
5258: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5259: stepName = "profile3.Lines2d.AddBy2Points"
5260: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5261: stepName = "profile3.Lines2d.AddBy2Points"
5262: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5263: stepName = "profile3.Lines2d.AddBy2Points"
5264: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5265: stepName = "profile3.Relations2d.AddKeypoint"
5266: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5267: stepName = "profile3.Relations2d.AddKeypoint"
5268: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5269: stepName = "profile3.Relations2d.AddKeypoint"
5270: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5271: stepName = "profile3.Relations2d.AddKeypoint"
5272: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5273: stepName = "profile3.Relations2d.AddFix"
5274: profile3.Relations2d.AddFix(line4)
5275: stepName = "profile3.Relations2d.AddFix"
5276: profile3.Relations2d.AddFix(line6)
5277: stepName = "profile3.Dimensions.Constraint"
5278: profile3.Dimensions.Constraint = False
5279: stepName = "profile3.Dimensions.AddLength"
5280: dimension8 = profile3.Dimensions.AddLength(line4)
5281: stepName = "profile3.Dimensions.AddLength"
5282: dimension9 = profile3.Dimensions.AddLength(line5)
5283: stepName = "profile3.End"
5284: validation10 = profile3.[End](12)
5285: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5286: stepName = "profile3.Visible"
5287: profile3.Visible = False
5288: stepName = "doc.SetGlobalParameter"
5289: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5290: stepName = "doc.SetGlobalParameter"
5291: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5292: stepName = "doc.SetGlobalParameter"
5293: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5294: stepName = "helpers.BodyVolume"
5295: volume11 = BodyVolume(doc)
5296: stepName = "doc.Models.AddBaseTab"
5297: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5298: stepName = "helpers.CheckFeature"
5299: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5300: stepName = "helpers.EdgeAt"
5301: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5302: stepName = "helpers.BodyVolume"
5303: volume14 = BodyVolume(doc)
5304: stepName = "model.Rounds.Add"
5305: array100 = TypedArray("Edge", New Object() {edge12})
5306: array101 = TypedArray("Double", New Object() {0.003})
5307: round13 = model.Rounds.Add(1, array100, array101)
5308: stepName = "helpers.CheckFeature"
5309: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
5311: stepName = "helpers.BasePlane"
5312: plane1 = BasePlane(doc, "XY")
5313: stepName = "doc.ProfileSets.Add"
5314: ps2 = doc.ProfileSets.Add()
5315: stepName = "ps2.Profiles.Add"
5316: profile3 = ps2.Profiles.Add(plane1)
5317: stepName = "profile3.Lines2d.AddBy2Points"
5318: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5319: stepName = "profile3.Lines2d.AddBy2Points"
5320: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5321: stepName = "profile3.Lines2d.AddBy2Points"
5322: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5323: stepName = "profile3.Lines2d.AddBy2Points"
5324: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5325: stepName = "profile3.Relations2d.AddKeypoint"
5326: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5327: stepName = "profile3.Relations2d.AddKeypoint"
5328: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5329: stepName = "profile3.Relations2d.AddKeypoint"
5330: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5331: stepName = "profile3.Relations2d.AddKeypoint"
5332: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5333: stepName = "profile3.Relations2d.AddFix"
5334: profile3.Relations2d.AddFix(line4)
5335: stepName = "profile3.Relations2d.AddFix"
5336: profile3.Relations2d.AddFix(line6)
5337: stepName = "profile3.Dimensions.Constraint"
5338: profile3.Dimensions.Constraint = False
5339: stepName = "profile3.Dimensions.AddLength"
5340: dimension8 = profile3.Dimensions.AddLength(line4)
5341: stepName = "profile3.Dimensions.AddLength"
5342: dimension9 = profile3.Dimensions.AddLength(line5)
5343: stepName = "profile3.End"
5344: validation10 = profile3.[End](12)
5345: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5346: stepName = "profile3.Visible"
5347: profile3.Visible = False
5348: stepName = "doc.SetGlobalParameter"
5349: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5350: stepName = "doc.SetGlobalParameter"
5351: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5352: stepName = "doc.SetGlobalParameter"
5353: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5354: stepName = "helpers.BodyVolume"
5355: volume11 = BodyVolume(doc)
5356: stepName = "doc.Models.AddBaseTab"
5357: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5358: stepName = "helpers.CheckFeature"
5359: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5360: stepName = "helpers.EdgeAt"
5361: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5362: stepName = "helpers.BodyVolume"
5363: volume14 = BodyVolume(doc)
5364: stepName = "model.Rounds.Add"
5365: array102 = TypedArray("Edge", New Object() {edge12})
5366: array103 = TypedArray("Double", New Object() {0.005})
5367: round13 = model.Rounds.Add(1, array102, array103)
5368: stepName = "helpers.CheckFeature"
5369: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
5371: stepName = "helpers.BasePlane"
5372: plane1 = BasePlane(doc, "XY")
5373: stepName = "doc.ProfileSets.Add"
5374: ps2 = doc.ProfileSets.Add()
5375: stepName = "ps2.Profiles.Add"
5376: profile3 = ps2.Profiles.Add(plane1)
5377: stepName = "profile3.Lines2d.AddBy2Points"
5378: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5379: stepName = "profile3.Lines2d.AddBy2Points"
5380: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5381: stepName = "profile3.Lines2d.AddBy2Points"
5382: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5383: stepName = "profile3.Lines2d.AddBy2Points"
5384: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5385: stepName = "profile3.Relations2d.AddKeypoint"
5386: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5387: stepName = "profile3.Relations2d.AddKeypoint"
5388: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5389: stepName = "profile3.Relations2d.AddKeypoint"
5390: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5391: stepName = "profile3.Relations2d.AddKeypoint"
5392: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5393: stepName = "profile3.Relations2d.AddFix"
5394: profile3.Relations2d.AddFix(line4)
5395: stepName = "profile3.Relations2d.AddFix"
5396: profile3.Relations2d.AddFix(line6)
5397: stepName = "profile3.Dimensions.Constraint"
5398: profile3.Dimensions.Constraint = False
5399: stepName = "profile3.Dimensions.AddLength"
5400: dimension8 = profile3.Dimensions.AddLength(line4)
5401: stepName = "profile3.Dimensions.AddLength"
5402: dimension9 = profile3.Dimensions.AddLength(line5)
5403: stepName = "profile3.End"
5404: validation10 = profile3.[End](12)
5405: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5406: stepName = "profile3.Visible"
5407: profile3.Visible = False
5408: stepName = "doc.SetGlobalParameter"
5409: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5410: stepName = "doc.SetGlobalParameter"
5411: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5412: stepName = "doc.SetGlobalParameter"
5413: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5414: stepName = "helpers.BodyVolume"
5415: volume11 = BodyVolume(doc)
5416: stepName = "doc.Models.AddBaseTab"
5417: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5418: stepName = "helpers.CheckFeature"
5419: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5420: stepName = "helpers.EdgeAt"
5421: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
5422: stepName = "helpers.EdgeAt"
5423: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
5424: stepName = "helpers.EdgeAt"
5425: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5426: stepName = "helpers.EdgeAt"
5427: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
5428: stepName = "helpers.BodyVolume"
5429: volume17 = BodyVolume(doc)
5430: stepName = "model.Rounds.Add"
5431: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
5432: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
5433: round16 = model.Rounds.Add(4, array104, array105)
5434: stepName = "helpers.CheckFeature"
5435: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
5437: stepName = "helpers.BasePlane"
5438: plane1 = BasePlane(doc, "XY")
5439: stepName = "doc.ProfileSets.Add"
5440: ps2 = doc.ProfileSets.Add()
5441: stepName = "ps2.Profiles.Add"
5442: profile3 = ps2.Profiles.Add(plane1)
5443: stepName = "profile3.Lines2d.AddBy2Points"
5444: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5445: stepName = "profile3.Lines2d.AddBy2Points"
5446: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5447: stepName = "profile3.Lines2d.AddBy2Points"
5448: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5449: stepName = "profile3.Lines2d.AddBy2Points"
5450: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5451: stepName = "profile3.Relations2d.AddKeypoint"
5452: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5453: stepName = "profile3.Relations2d.AddKeypoint"
5454: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5455: stepName = "profile3.Relations2d.AddKeypoint"
5456: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5457: stepName = "profile3.Relations2d.AddKeypoint"
5458: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5459: stepName = "profile3.Relations2d.AddFix"
5460: profile3.Relations2d.AddFix(line4)
5461: stepName = "profile3.Relations2d.AddFix"
5462: profile3.Relations2d.AddFix(line6)
5463: stepName = "profile3.Dimensions.Constraint"
5464: profile3.Dimensions.Constraint = False
5465: stepName = "profile3.Dimensions.AddLength"
5466: dimension8 = profile3.Dimensions.AddLength(line4)
5467: stepName = "profile3.Dimensions.AddLength"
5468: dimension9 = profile3.Dimensions.AddLength(line5)
5469: stepName = "profile3.End"
5470: validation10 = profile3.[End](12)
5471: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5472: stepName = "profile3.Visible"
5473: profile3.Visible = False
5474: stepName = "doc.SetGlobalParameter"
5475: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5476: stepName = "doc.SetGlobalParameter"
5477: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5478: stepName = "doc.SetGlobalParameter"
5479: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5480: stepName = "helpers.BodyVolume"
5481: volume11 = BodyVolume(doc)
5482: stepName = "doc.Models.AddBaseTab"
5483: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5484: stepName = "helpers.CheckFeature"
5485: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5486: stepName = "helpers.FaceAt"
5487: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5488: stepName = "doc.RefPlanes.AddParallelByDistance"
5489: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5490: stepName = "doc.ProfileSets.Add"
5491: ps14 = doc.ProfileSets.Add()
5492: stepName = "ps14.Profiles.Add"
5493: profile15 = ps14.Profiles.Add(plane13)
5494: stepName = "profile15.Holes2d.Add"
5495: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5496: stepName = "profile15.End"
5497: validation17 = profile15.[End](1)
5498: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5499: stepName = "profile15.Visible"
5500: profile15.Visible = False
5501: stepName = "doc.HoleDataCollection.Add"
5502: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5503: stepName = "helpers.BodyVolume"
5504: volume20 = BodyVolume(doc)
5505: stepName = "model.Holes.AddThroughAll"
5506: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5507: stepName = "helpers.CheckFeature"
5508: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
5510: stepName = "helpers.BasePlane"
5511: plane1 = BasePlane(doc, "XY")
5512: stepName = "doc.ProfileSets.Add"
5513: ps2 = doc.ProfileSets.Add()
5514: stepName = "ps2.Profiles.Add"
5515: profile3 = ps2.Profiles.Add(plane1)
5516: stepName = "profile3.Lines2d.AddBy2Points"
5517: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5518: stepName = "profile3.Lines2d.AddBy2Points"
5519: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5520: stepName = "profile3.Lines2d.AddBy2Points"
5521: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5522: stepName = "profile3.Lines2d.AddBy2Points"
5523: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5524: stepName = "profile3.Relations2d.AddKeypoint"
5525: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5526: stepName = "profile3.Relations2d.AddKeypoint"
5527: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5528: stepName = "profile3.Relations2d.AddKeypoint"
5529: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5530: stepName = "profile3.Relations2d.AddKeypoint"
5531: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5532: stepName = "profile3.Relations2d.AddFix"
5533: profile3.Relations2d.AddFix(line4)
5534: stepName = "profile3.Relations2d.AddFix"
5535: profile3.Relations2d.AddFix(line6)
5536: stepName = "profile3.Dimensions.Constraint"
5537: profile3.Dimensions.Constraint = False
5538: stepName = "profile3.Dimensions.AddLength"
5539: dimension8 = profile3.Dimensions.AddLength(line4)
5540: stepName = "profile3.Dimensions.AddLength"
5541: dimension9 = profile3.Dimensions.AddLength(line5)
5542: stepName = "profile3.End"
5543: validation10 = profile3.[End](12)
5544: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5545: stepName = "profile3.Visible"
5546: profile3.Visible = False
5547: stepName = "doc.SetGlobalParameter"
5548: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5549: stepName = "doc.SetGlobalParameter"
5550: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5551: stepName = "doc.SetGlobalParameter"
5552: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5553: stepName = "helpers.BodyVolume"
5554: volume11 = BodyVolume(doc)
5555: stepName = "doc.Models.AddBaseTab"
5556: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5557: stepName = "helpers.CheckFeature"
5558: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5559: stepName = "helpers.FaceAt"
5560: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5561: stepName = "doc.RefPlanes.AddParallelByDistance"
5562: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5563: stepName = "doc.ProfileSets.Add"
5564: ps14 = doc.ProfileSets.Add()
5565: stepName = "ps14.Profiles.Add"
5566: profile15 = ps14.Profiles.Add(plane13)
5567: stepName = "profile15.Holes2d.Add"
5568: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5569: stepName = "profile15.End"
5570: validation17 = profile15.[End](1)
5571: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5572: stepName = "profile15.Visible"
5573: profile15.Visible = False
5574: stepName = "doc.HoleDataCollection.Add"
5575: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5576: stepName = "helpers.BodyVolume"
5577: volume20 = BodyVolume(doc)
5578: stepName = "model.Holes.AddThroughAll"
5579: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5580: stepName = "helpers.CheckFeature"
5581: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5582: stepName = "helpers.BasePlane"
5583: plane21 = BasePlane(doc, "XY")
5584: stepName = "helpers.BodyVolume"
5585: volume23 = BodyVolume(doc)
5586: stepName = "model.Patterns.AddByRectangular"
5587: array106 = TypedArray("Hole", New Object() {hole19})
5588: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5589: stepName = "helpers.CheckFeature"
5590: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
5592: stepName = "helpers.BasePlane"
5593: plane1 = BasePlane(doc, "XY")
5594: stepName = "doc.ProfileSets.Add"
5595: ps2 = doc.ProfileSets.Add()
5596: stepName = "ps2.Profiles.Add"
5597: profile3 = ps2.Profiles.Add(plane1)
5598: stepName = "profile3.Lines2d.AddBy2Points"
5599: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5600: stepName = "profile3.Lines2d.AddBy2Points"
5601: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5602: stepName = "profile3.Lines2d.AddBy2Points"
5603: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5604: stepName = "profile3.Lines2d.AddBy2Points"
5605: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5606: stepName = "profile3.Relations2d.AddKeypoint"
5607: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5608: stepName = "profile3.Relations2d.AddKeypoint"
5609: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5610: stepName = "profile3.Relations2d.AddKeypoint"
5611: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5612: stepName = "profile3.Relations2d.AddKeypoint"
5613: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5614: stepName = "profile3.Relations2d.AddFix"
5615: profile3.Relations2d.AddFix(line4)
5616: stepName = "profile3.Relations2d.AddFix"
5617: profile3.Relations2d.AddFix(line6)
5618: stepName = "profile3.Dimensions.Constraint"
5619: profile3.Dimensions.Constraint = False
5620: stepName = "profile3.Dimensions.AddLength"
5621: dimension8 = profile3.Dimensions.AddLength(line4)
5622: stepName = "profile3.Dimensions.AddLength"
5623: dimension9 = profile3.Dimensions.AddLength(line5)
5624: stepName = "profile3.End"
5625: validation10 = profile3.[End](12)
5626: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5627: stepName = "profile3.Visible"
5628: profile3.Visible = False
5629: stepName = "doc.SetGlobalParameter"
5630: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5631: stepName = "doc.SetGlobalParameter"
5632: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5633: stepName = "doc.SetGlobalParameter"
5634: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5635: stepName = "helpers.BodyVolume"
5636: volume11 = BodyVolume(doc)
5637: stepName = "doc.Models.AddBaseTab"
5638: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5639: stepName = "helpers.CheckFeature"
5640: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5641: stepName = "helpers.FaceAt"
5642: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5643: stepName = "doc.RefPlanes.AddParallelByDistance"
5644: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5645: stepName = "doc.ProfileSets.Add"
5646: ps14 = doc.ProfileSets.Add()
5647: stepName = "ps14.Profiles.Add"
5648: profile15 = ps14.Profiles.Add(plane13)
5649: stepName = "profile15.Holes2d.Add"
5650: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5651: stepName = "profile15.End"
5652: validation17 = profile15.[End](1)
5653: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5654: stepName = "profile15.Visible"
5655: profile15.Visible = False
5656: stepName = "doc.HoleDataCollection.Add"
5657: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5658: stepName = "helpers.BodyVolume"
5659: volume20 = BodyVolume(doc)
5660: stepName = "model.Holes.AddThroughAll"
5661: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5662: stepName = "helpers.CheckFeature"
5663: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5664: stepName = "helpers.BasePlane"
5665: plane21 = BasePlane(doc, "XY")
5666: stepName = "helpers.BodyVolume"
5667: volume23 = BodyVolume(doc)
5668: stepName = "model.Patterns.AddByRectangular"
5669: array107 = TypedArray("Hole", New Object() {hole19})
5670: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5671: stepName = "helpers.CheckFeature"
5672: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5673: stepName = "helpers.BasePlane"
5674: plane24 = BasePlane(doc, "YZ")
5675: stepName = "doc.RefPlanes.AddParallelByDistance"
5676: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5677: stepName = "helpers.BasePlane"
5678: plane26 = BasePlane(doc, "YZ")
5679: stepName = "doc.RefPlanes.AddParallelByDistance"
5680: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5681: stepName = "helpers.BodyVolume"
5682: volume29 = BodyVolume(doc)
5683: stepName = "model.MirrorCopies.Add"
5684: array108 = TypedArray("Object", New Object() {hole19, pattern22})
5685: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
5686: stepName = "helpers.CheckFeature"
5687: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
5689: stepName = "helpers.BasePlane"
5690: plane1 = BasePlane(doc, "XY")
5691: stepName = "doc.ProfileSets.Add"
5692: ps2 = doc.ProfileSets.Add()
5693: stepName = "ps2.Profiles.Add"
5694: profile3 = ps2.Profiles.Add(plane1)
5695: stepName = "profile3.Lines2d.AddBy2Points"
5696: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5697: stepName = "profile3.Lines2d.AddBy2Points"
5698: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5699: stepName = "profile3.Lines2d.AddBy2Points"
5700: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5701: stepName = "profile3.Lines2d.AddBy2Points"
5702: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5703: stepName = "profile3.Relations2d.AddKeypoint"
5704: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5705: stepName = "profile3.Relations2d.AddKeypoint"
5706: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5707: stepName = "profile3.Relations2d.AddKeypoint"
5708: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5709: stepName = "profile3.Relations2d.AddKeypoint"
5710: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5711: stepName = "profile3.Relations2d.AddFix"
5712: profile3.Relations2d.AddFix(line4)
5713: stepName = "profile3.Relations2d.AddFix"
5714: profile3.Relations2d.AddFix(line6)
5715: stepName = "profile3.Dimensions.Constraint"
5716: profile3.Dimensions.Constraint = False
5717: stepName = "profile3.Dimensions.AddLength"
5718: dimension8 = profile3.Dimensions.AddLength(line4)
5719: stepName = "profile3.Dimensions.AddLength"
5720: dimension9 = profile3.Dimensions.AddLength(line5)
5721: stepName = "profile3.End"
5722: validation10 = profile3.[End](12)
5723: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5724: stepName = "profile3.Visible"
5725: profile3.Visible = False
5726: stepName = "doc.SetGlobalParameter"
5727: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5728: stepName = "doc.SetGlobalParameter"
5729: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5730: stepName = "doc.SetGlobalParameter"
5731: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5732: stepName = "helpers.BodyVolume"
5733: volume11 = BodyVolume(doc)
5734: stepName = "doc.Models.AddBaseTab"
5735: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5736: stepName = "helpers.CheckFeature"
5737: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5738: stepName = "helpers.FaceAt"
5739: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5740: stepName = "doc.RefPlanes.AddParallelByDistance"
5741: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5742: stepName = "doc.ProfileSets.Add"
5743: ps14 = doc.ProfileSets.Add()
5744: stepName = "ps14.Profiles.Add"
5745: profile15 = ps14.Profiles.Add(plane13)
5746: stepName = "profile15.Holes2d.Add"
5747: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5748: stepName = "profile15.End"
5749: validation17 = profile15.[End](1)
5750: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5751: stepName = "profile15.Visible"
5752: profile15.Visible = False
5753: stepName = "doc.HoleDataCollection.Add"
5754: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5755: stepName = "helpers.BodyVolume"
5756: volume20 = BodyVolume(doc)
5757: stepName = "model.Holes.AddThroughAll"
5758: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5759: stepName = "helpers.CheckFeature"
5760: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5761: stepName = "helpers.BasePlane"
5762: plane21 = BasePlane(doc, "XY")
5763: stepName = "helpers.BodyVolume"
5764: volume23 = BodyVolume(doc)
5765: stepName = "model.Patterns.AddByRectangular"
5766: array109 = TypedArray("Hole", New Object() {hole19})
5767: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5768: stepName = "helpers.CheckFeature"
5769: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5770: stepName = "helpers.BasePlane"
5771: plane24 = BasePlane(doc, "YZ")
5772: stepName = "doc.RefPlanes.AddParallelByDistance"
5773: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5774: stepName = "helpers.BasePlane"
5775: plane26 = BasePlane(doc, "YZ")
5776: stepName = "doc.RefPlanes.AddParallelByDistance"
5777: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5778: stepName = "helpers.BodyVolume"
5779: volume29 = BodyVolume(doc)
5780: stepName = "model.MirrorCopies.Add"
5781: array110 = TypedArray("Object", New Object() {hole19, pattern22})
5782: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
5783: stepName = "helpers.CheckFeature"
5784: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
5785: stepName = "helpers.MakeFlatPattern"
5786: MakeFlatPattern(doc, model)
            Case "A01a"
5788: stepName = "helpers.Dependency"
5789: filename1 = Dependency("P01a")
5790: stepName = "doc.Occurrences.AddByFilename"
5791: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5792: stepName = "helpers.ClearInitialRelations"
5793: ClearInitialRelations(occurrence2)
5794: stepName = "occurrence2.PutTransform"
5795: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5796: stepName = "doc.Relations3d.AddGround"
5797: ground3 = doc.Relations3d.AddGround(occurrence2)
5798: stepName = "helpers.Dependency"
5799: filename4 = Dependency("P02a")
5800: stepName = "doc.Occurrences.AddByFilename"
5801: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5802: stepName = "helpers.ClearInitialRelations"
5803: ClearInitialRelations(occurrence5)
5804: stepName = "occurrence5.PutTransform"
5805: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5806: stepName = "helpers.CheckAssembly"
5807: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
5809: stepName = "helpers.Dependency"
5810: filename1 = Dependency("P01a")
5811: stepName = "doc.Occurrences.AddByFilename"
5812: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5813: stepName = "helpers.ClearInitialRelations"
5814: ClearInitialRelations(occurrence2)
5815: stepName = "occurrence2.PutTransform"
5816: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5817: stepName = "doc.Relations3d.AddGround"
5818: ground3 = doc.Relations3d.AddGround(occurrence2)
5819: stepName = "helpers.Dependency"
5820: filename4 = Dependency("P02a")
5821: stepName = "doc.Occurrences.AddByFilename"
5822: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5823: stepName = "helpers.ClearInitialRelations"
5824: ClearInitialRelations(occurrence5)
5825: stepName = "occurrence5.PutTransform"
5826: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5827: stepName = "ground3.Delete"
5828: ground3.Delete()
5829: stepName = "helpers.CheckAssembly"
5830: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
5832: stepName = "helpers.Dependency"
5833: filename1 = Dependency("P01a")
5834: stepName = "doc.Occurrences.AddByFilename"
5835: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5836: stepName = "helpers.ClearInitialRelations"
5837: ClearInitialRelations(occurrence2)
5838: stepName = "occurrence2.PutTransform"
5839: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5840: stepName = "doc.Relations3d.AddGround"
5841: ground3 = doc.Relations3d.AddGround(occurrence2)
5842: stepName = "helpers.Dependency"
5843: filename4 = Dependency("P02a")
5844: stepName = "doc.Occurrences.AddByFilename"
5845: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5846: stepName = "helpers.ClearInitialRelations"
5847: ClearInitialRelations(occurrence5)
5848: stepName = "occurrence5.PutTransform"
5849: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5850: stepName = "doc.Relations3d.AddGround"
5851: ground6 = doc.Relations3d.AddGround(occurrence5)
5852: stepName = "helpers.CheckAssembly"
5853: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
5855: stepName = "helpers.Dependency"
5856: filename1 = Dependency("P01a")
5857: stepName = "doc.Occurrences.AddByFilename"
5858: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5859: stepName = "helpers.ClearInitialRelations"
5860: ClearInitialRelations(occurrence2)
5861: stepName = "occurrence2.PutTransform"
5862: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5863: stepName = "doc.Relations3d.AddGround"
5864: ground3 = doc.Relations3d.AddGround(occurrence2)
5865: stepName = "helpers.Dependency"
5866: filename4 = Dependency("P02a")
5867: stepName = "doc.Occurrences.AddByFilename"
5868: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5869: stepName = "helpers.ClearInitialRelations"
5870: ClearInitialRelations(occurrence5)
5871: stepName = "occurrence5.PutTransform"
5872: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5873: stepName = "occurrence5.Visible"
5874: occurrence5.Visible = False
5875: stepName = "helpers.CheckAssembly"
5876: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
5878: stepName = "helpers.Dependency"
5879: filename1 = Dependency("P01a")
5880: stepName = "doc.Occurrences.AddByFilename"
5881: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5882: stepName = "helpers.ClearInitialRelations"
5883: ClearInitialRelations(occurrence2)
5884: stepName = "occurrence2.PutTransform"
5885: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5886: stepName = "doc.Relations3d.AddGround"
5887: ground3 = doc.Relations3d.AddGround(occurrence2)
5888: stepName = "helpers.Dependency"
5889: filename4 = Dependency("P02a")
5890: stepName = "doc.Occurrences.AddByFilename"
5891: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5892: stepName = "helpers.ClearInitialRelations"
5893: ClearInitialRelations(occurrence5)
5894: stepName = "occurrence5.PutTransform"
5895: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5896: stepName = "helpers.SuppressOccurrence"
5897: SuppressOccurrence(occurrence5, True)
5898: stepName = "helpers.CheckAssembly"
5899: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
5901: stepName = "helpers.Dependency"
5902: filename1 = Dependency("P01a")
5903: stepName = "doc.Occurrences.AddByFilename"
5904: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5905: stepName = "helpers.ClearInitialRelations"
5906: ClearInitialRelations(occurrence2)
5907: stepName = "occurrence2.PutTransform"
5908: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5909: stepName = "doc.Relations3d.AddGround"
5910: ground3 = doc.Relations3d.AddGround(occurrence2)
5911: stepName = "helpers.Dependency"
5912: filename4 = Dependency("P02a")
5913: stepName = "doc.Occurrences.AddByFilename"
5914: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5915: stepName = "helpers.ClearInitialRelations"
5916: ClearInitialRelations(occurrence5)
5917: stepName = "occurrence5.PutTransform"
5918: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5919: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5920: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5921: stepName = "helpers.FaceAt"
5922: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5923: stepName = "doc.CreateReference"
5924: reference8 = doc.CreateReference(occurrence5, face7)
5925: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5926: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5927: stepName = "helpers.FaceAt"
5928: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
5929: stepName = "doc.CreateReference"
5930: reference11 = doc.CreateReference(occurrence2, face10)
5931: stepName = "doc.Relations3d.AddPlanar"
5932: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5933: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
5934: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
5935: stepName = "relation12.FixedOffset"
5936: relation12.FixedOffset = True
5937: stepName = "relation12.Offset"
5938: relation12.Offset = 0.0
5939: stepName = "relation12.NormalsAligned"
5940: relation12.NormalsAligned = False
5941: stepName = "helpers.CheckJoint"
5942: CheckJoint(relation12, "planar", 0.0, 0.0, False)
5943: stepName = "helpers.CheckAssembly"
5944: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
5946: stepName = "helpers.Dependency"
5947: filename1 = Dependency("P01a")
5948: stepName = "doc.Occurrences.AddByFilename"
5949: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5950: stepName = "helpers.ClearInitialRelations"
5951: ClearInitialRelations(occurrence2)
5952: stepName = "occurrence2.PutTransform"
5953: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5954: stepName = "doc.Relations3d.AddGround"
5955: ground3 = doc.Relations3d.AddGround(occurrence2)
5956: stepName = "helpers.Dependency"
5957: filename4 = Dependency("P02a")
5958: stepName = "doc.Occurrences.AddByFilename"
5959: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5960: stepName = "helpers.ClearInitialRelations"
5961: ClearInitialRelations(occurrence5)
5962: stepName = "occurrence5.PutTransform"
5963: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5964: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5965: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5966: stepName = "helpers.FaceAt"
5967: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5968: stepName = "doc.CreateReference"
5969: reference8 = doc.CreateReference(occurrence5, face7)
5970: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5971: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5972: stepName = "helpers.FaceAt"
5973: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
5974: stepName = "doc.CreateReference"
5975: reference11 = doc.CreateReference(occurrence2, face10)
5976: stepName = "doc.Relations3d.AddPlanar"
5977: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5978: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
5979: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
5980: stepName = "relation12.FixedOffset"
5981: relation12.FixedOffset = True
5982: stepName = "relation12.Offset"
5983: relation12.Offset = 0.005
5984: stepName = "relation12.NormalsAligned"
5985: relation12.NormalsAligned = False
5986: stepName = "helpers.CheckJoint"
5987: CheckJoint(relation12, "planar", 0.005, 0.0, False)
5988: stepName = "helpers.CheckAssembly"
5989: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
5991: stepName = "helpers.Dependency"
5992: filename1 = Dependency("P01a")
5993: stepName = "doc.Occurrences.AddByFilename"
5994: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5995: stepName = "helpers.ClearInitialRelations"
5996: ClearInitialRelations(occurrence2)
5997: stepName = "occurrence2.PutTransform"
5998: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5999: stepName = "doc.Relations3d.AddGround"
6000: ground3 = doc.Relations3d.AddGround(occurrence2)
6001: stepName = "helpers.Dependency"
6002: filename4 = Dependency("P02a")
6003: stepName = "doc.Occurrences.AddByFilename"
6004: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6005: stepName = "helpers.ClearInitialRelations"
6006: ClearInitialRelations(occurrence5)
6007: stepName = "occurrence5.PutTransform"
6008: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6009: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6010: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6011: stepName = "helpers.FaceAt"
6012: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6013: stepName = "doc.CreateReference"
6014: reference8 = doc.CreateReference(occurrence5, face7)
6015: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6016: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6017: stepName = "helpers.FaceAt"
6018: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6019: stepName = "doc.CreateReference"
6020: reference11 = doc.CreateReference(occurrence2, face10)
6021: stepName = "doc.Relations3d.AddPlanar"
6022: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6023: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6024: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
6025: stepName = "relation12.FixedOffset"
6026: relation12.FixedOffset = True
6027: stepName = "relation12.Offset"
6028: relation12.Offset = 0.0
6029: stepName = "relation12.NormalsAligned"
6030: relation12.NormalsAligned = True
6031: stepName = "helpers.CheckJoint"
6032: CheckJoint(relation12, "planar", 0.0, 0.0, True)
6033: stepName = "helpers.CheckAssembly"
6034: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
6036: stepName = "helpers.Dependency"
6037: filename1 = Dependency("P01a")
6038: stepName = "doc.Occurrences.AddByFilename"
6039: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6040: stepName = "helpers.ClearInitialRelations"
6041: ClearInitialRelations(occurrence2)
6042: stepName = "occurrence2.PutTransform"
6043: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6044: stepName = "doc.Relations3d.AddGround"
6045: ground3 = doc.Relations3d.AddGround(occurrence2)
6046: stepName = "helpers.Dependency"
6047: filename4 = Dependency("P02a")
6048: stepName = "doc.Occurrences.AddByFilename"
6049: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6050: stepName = "helpers.ClearInitialRelations"
6051: ClearInitialRelations(occurrence5)
6052: stepName = "occurrence5.PutTransform"
6053: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6054: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6055: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6056: stepName = "helpers.FaceAt"
6057: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6058: stepName = "doc.CreateReference"
6059: reference8 = doc.CreateReference(occurrence5, face7)
6060: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6061: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6062: stepName = "helpers.FaceAt"
6063: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6064: stepName = "doc.CreateReference"
6065: reference11 = doc.CreateReference(occurrence2, face10)
6066: stepName = "doc.Relations3d.AddPlanar"
6067: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6068: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6069: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
6070: stepName = "relation12.FixedOffset"
6071: relation12.FixedOffset = True
6072: stepName = "relation12.Offset"
6073: relation12.Offset = 0.005
6074: stepName = "relation12.NormalsAligned"
6075: relation12.NormalsAligned = True
6076: stepName = "helpers.CheckJoint"
6077: CheckJoint(relation12, "planar", 0.005, 0.0, True)
6078: stepName = "helpers.CheckAssembly"
6079: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
6081: stepName = "helpers.Dependency"
6082: filename1 = Dependency("P01a")
6083: stepName = "doc.Occurrences.AddByFilename"
6084: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6085: stepName = "helpers.ClearInitialRelations"
6086: ClearInitialRelations(occurrence2)
6087: stepName = "occurrence2.PutTransform"
6088: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6089: stepName = "doc.Relations3d.AddGround"
6090: ground3 = doc.Relations3d.AddGround(occurrence2)
6091: stepName = "helpers.Dependency"
6092: filename4 = Dependency("P02a")
6093: stepName = "doc.Occurrences.AddByFilename"
6094: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6095: stepName = "helpers.ClearInitialRelations"
6096: ClearInitialRelations(occurrence5)
6097: stepName = "occurrence5.PutTransform"
6098: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6099: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6100: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6101: stepName = "helpers.FaceAt"
6102: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6103: stepName = "doc.CreateReference"
6104: reference8 = doc.CreateReference(occurrence2, face7)
6105: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6106: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6107: stepName = "helpers.FaceAt"
6108: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6109: stepName = "doc.CreateReference"
6110: reference11 = doc.CreateReference(occurrence5, face10)
6111: stepName = "doc.Relations3d.AddAngular"
6112: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
6113: stepName = "helpers.CheckJoint"
6114: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
6115: stepName = "helpers.CheckAssembly"
6116: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
6118: stepName = "helpers.Dependency"
6119: filename1 = Dependency("P01a")
6120: stepName = "doc.Occurrences.AddByFilename"
6121: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6122: stepName = "helpers.ClearInitialRelations"
6123: ClearInitialRelations(occurrence2)
6124: stepName = "occurrence2.PutTransform"
6125: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6126: stepName = "doc.Relations3d.AddGround"
6127: ground3 = doc.Relations3d.AddGround(occurrence2)
6128: stepName = "helpers.Dependency"
6129: filename4 = Dependency("P02a")
6130: stepName = "doc.Occurrences.AddByFilename"
6131: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6132: stepName = "helpers.ClearInitialRelations"
6133: ClearInitialRelations(occurrence5)
6134: stepName = "occurrence5.PutTransform"
6135: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6136: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6137: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6138: stepName = "helpers.FaceAt"
6139: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6140: stepName = "doc.CreateReference"
6141: reference8 = doc.CreateReference(occurrence2, face7)
6142: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6143: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6144: stepName = "helpers.FaceAt"
6145: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6146: stepName = "doc.CreateReference"
6147: reference11 = doc.CreateReference(occurrence5, face10)
6148: stepName = "doc.Relations3d.AddAngular"
6149: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
6150: stepName = "helpers.CheckJoint"
6151: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
6152: stepName = "helpers.CheckAssembly"
6153: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
6155: stepName = "helpers.Dependency"
6156: filename1 = Dependency("P03a")
6157: stepName = "doc.Occurrences.AddByFilename"
6158: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6159: stepName = "helpers.ClearInitialRelations"
6160: ClearInitialRelations(occurrence2)
6161: stepName = "occurrence2.PutTransform"
6162: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6163: stepName = "doc.Relations3d.AddGround"
6164: ground3 = doc.Relations3d.AddGround(occurrence2)
6165: stepName = "helpers.Dependency"
6166: filename4 = Dependency("P16a")
6167: stepName = "doc.Occurrences.AddByFilename"
6168: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6169: stepName = "helpers.ClearInitialRelations"
6170: ClearInitialRelations(occurrence5)
6171: stepName = "occurrence5.PutTransform"
6172: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6173: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6174: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6175: stepName = "helpers.CurvedEdgeAt"
6176: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6177: stepName = "doc.CreateReference"
6178: reference8 = doc.CreateReference(occurrence5, edge7)
6179: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6180: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6181: stepName = "helpers.CurvedEdgeAt"
6182: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6183: stepName = "doc.CreateReference"
6184: reference11 = doc.CreateReference(occurrence2, edge10)
6185: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6186: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6187: stepName = "helpers.FaceAt"
6188: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6189: stepName = "doc.CreateReference"
6190: reference14 = doc.CreateReference(occurrence5, face13)
6191: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6192: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6193: stepName = "helpers.FaceAt"
6194: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6195: stepName = "doc.CreateReference"
6196: reference17 = doc.CreateReference(occurrence2, face16)
6197: stepName = "doc.Relations3d.AddAxial"
6198: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6199: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6200: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6201: stepName = "helpers.FaceAt"
6202: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6203: stepName = "doc.CreateReference"
6204: reference21 = doc.CreateReference(occurrence5, face20)
6205: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6206: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6207: stepName = "helpers.FaceAt"
6208: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6209: stepName = "doc.CreateReference"
6210: reference24 = doc.CreateReference(occurrence2, face23)
6211: stepName = "doc.Relations3d.AddPlanar"
6212: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6213: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6214: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
6215: stepName = "relation25.FixedOffset"
6216: relation25.FixedOffset = True
6217: stepName = "relation25.Offset"
6218: relation25.Offset = 0.0
6219: stepName = "relation25.NormalsAligned"
6220: relation25.NormalsAligned = False
6221: stepName = "helpers.CheckJoint"
6222: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6223: stepName = "helpers.CheckJoint"
6224: CheckJoint(relation25, "planar", 0.0, 0.0, False)
6225: stepName = "helpers.CheckAssembly"
6226: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
6228: stepName = "helpers.Dependency"
6229: filename1 = Dependency("P03a")
6230: stepName = "doc.Occurrences.AddByFilename"
6231: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6232: stepName = "helpers.ClearInitialRelations"
6233: ClearInitialRelations(occurrence2)
6234: stepName = "occurrence2.PutTransform"
6235: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6236: stepName = "doc.Relations3d.AddGround"
6237: ground3 = doc.Relations3d.AddGround(occurrence2)
6238: stepName = "helpers.Dependency"
6239: filename4 = Dependency("P16a")
6240: stepName = "doc.Occurrences.AddByFilename"
6241: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6242: stepName = "helpers.ClearInitialRelations"
6243: ClearInitialRelations(occurrence5)
6244: stepName = "occurrence5.PutTransform"
6245: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6246: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6247: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6248: stepName = "helpers.CurvedEdgeAt"
6249: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6250: stepName = "doc.CreateReference"
6251: reference8 = doc.CreateReference(occurrence5, edge7)
6252: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6253: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6254: stepName = "helpers.CurvedEdgeAt"
6255: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6256: stepName = "doc.CreateReference"
6257: reference11 = doc.CreateReference(occurrence2, edge10)
6258: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6259: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6260: stepName = "helpers.FaceAt"
6261: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6262: stepName = "doc.CreateReference"
6263: reference14 = doc.CreateReference(occurrence5, face13)
6264: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6265: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6266: stepName = "helpers.FaceAt"
6267: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6268: stepName = "doc.CreateReference"
6269: reference17 = doc.CreateReference(occurrence2, face16)
6270: stepName = "doc.Relations3d.AddAxial"
6271: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6272: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6273: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6274: stepName = "helpers.FaceAt"
6275: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6276: stepName = "doc.CreateReference"
6277: reference21 = doc.CreateReference(occurrence5, face20)
6278: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6279: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6280: stepName = "helpers.FaceAt"
6281: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6282: stepName = "doc.CreateReference"
6283: reference24 = doc.CreateReference(occurrence2, face23)
6284: stepName = "doc.Relations3d.AddPlanar"
6285: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6286: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6287: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
6288: stepName = "relation25.FixedOffset"
6289: relation25.FixedOffset = True
6290: stepName = "relation25.Offset"
6291: relation25.Offset = 0.002
6292: stepName = "relation25.NormalsAligned"
6293: relation25.NormalsAligned = False
6294: stepName = "helpers.CheckJoint"
6295: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6296: stepName = "helpers.CheckJoint"
6297: CheckJoint(relation25, "planar", 0.002, 0.0, False)
6298: stepName = "helpers.CheckAssembly"
6299: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
6301: stepName = "helpers.Dependency"
6302: filename1 = Dependency("P01a")
6303: stepName = "doc.Occurrences.AddByFilename"
6304: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6305: stepName = "helpers.ClearInitialRelations"
6306: ClearInitialRelations(occurrence2)
6307: stepName = "occurrence2.PutTransform"
6308: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6309: stepName = "doc.Relations3d.AddGround"
6310: ground3 = doc.Relations3d.AddGround(occurrence2)
6311: stepName = "helpers.Dependency"
6312: filename4 = Dependency("P16a")
6313: stepName = "doc.Occurrences.AddByFilename"
6314: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6315: stepName = "helpers.ClearInitialRelations"
6316: ClearInitialRelations(occurrence5)
6317: stepName = "occurrence5.PutTransform"
6318: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6319: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6320: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6321: stepName = "helpers.FaceAt"
6322: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6323: stepName = "doc.CreateReference"
6324: reference8 = doc.CreateReference(occurrence5, face7)
6325: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6326: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6327: stepName = "helpers.FaceAt"
6328: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6329: stepName = "doc.CreateReference"
6330: reference11 = doc.CreateReference(occurrence2, face10)
6331: stepName = "doc.Relations3d.AddTangent"
6332: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6333: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6334: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
6335: stepName = "helpers.CheckJoint"
6336: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6337: stepName = "helpers.CheckAssembly"
6338: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
6340: stepName = "helpers.Dependency"
6341: filename1 = Dependency("P01a")
6342: stepName = "doc.Occurrences.AddByFilename"
6343: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6344: stepName = "helpers.ClearInitialRelations"
6345: ClearInitialRelations(occurrence2)
6346: stepName = "occurrence2.PutTransform"
6347: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6348: stepName = "doc.Relations3d.AddGround"
6349: ground3 = doc.Relations3d.AddGround(occurrence2)
6350: stepName = "helpers.Dependency"
6351: filename4 = Dependency("P16a")
6352: stepName = "doc.Occurrences.AddByFilename"
6353: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6354: stepName = "helpers.ClearInitialRelations"
6355: ClearInitialRelations(occurrence5)
6356: stepName = "occurrence5.PutTransform"
6357: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6358: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6359: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6360: stepName = "helpers.FaceAt"
6361: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6362: stepName = "doc.CreateReference"
6363: reference8 = doc.CreateReference(occurrence5, face7)
6364: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6365: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6366: stepName = "helpers.FaceAt"
6367: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6368: stepName = "doc.CreateReference"
6369: reference11 = doc.CreateReference(occurrence2, face10)
6370: stepName = "doc.Relations3d.AddTangent"
6371: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6372: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6373: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
6374: stepName = "helpers.CheckJoint"
6375: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6376: stepName = "helpers.CheckAssembly"
6377: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
6379: stepName = "helpers.Dependency"
6380: filename1 = Dependency("P01a")
6381: stepName = "doc.Occurrences.AddByFilename"
6382: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6383: stepName = "helpers.ClearInitialRelations"
6384: ClearInitialRelations(occurrence2)
6385: stepName = "occurrence2.PutTransform"
6386: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6387: stepName = "doc.Relations3d.AddGround"
6388: ground3 = doc.Relations3d.AddGround(occurrence2)
6389: stepName = "helpers.Dependency"
6390: filename4 = Dependency("P02a")
6391: stepName = "doc.Occurrences.AddByFilename"
6392: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6393: stepName = "helpers.ClearInitialRelations"
6394: ClearInitialRelations(occurrence5)
6395: stepName = "occurrence5.PutTransform"
6396: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6397: stepName = "helpers.CheckAssembly"
6398: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
6400: stepName = "helpers.Dependency"
6401: filename1 = Dependency("P01a")
6402: stepName = "doc.Occurrences.AddByFilename"
6403: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6404: stepName = "helpers.ClearInitialRelations"
6405: ClearInitialRelations(occurrence2)
6406: stepName = "occurrence2.PutTransform"
6407: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6408: stepName = "doc.Relations3d.AddGround"
6409: ground3 = doc.Relations3d.AddGround(occurrence2)
6410: stepName = "helpers.Dependency"
6411: filename4 = Dependency("P02a")
6412: stepName = "doc.Occurrences.AddByFilename"
6413: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6414: stepName = "helpers.ClearInitialRelations"
6415: ClearInitialRelations(occurrence5)
6416: stepName = "occurrence5.PutTransform"
6417: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6418: stepName = "helpers.CheckAssembly"
6419: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
6421: stepName = "helpers.Dependency"
6422: filename1 = Dependency("P01a")
6423: stepName = "doc.Occurrences.AddByFilename"
6424: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6425: stepName = "helpers.ClearInitialRelations"
6426: ClearInitialRelations(occurrence2)
6427: stepName = "occurrence2.PutTransform"
6428: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6429: stepName = "doc.Relations3d.AddGround"
6430: ground3 = doc.Relations3d.AddGround(occurrence2)
6431: stepName = "helpers.Dependency"
6432: filename4 = Dependency("P02a")
6433: stepName = "doc.Occurrences.AddByFilename"
6434: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6435: stepName = "helpers.ClearInitialRelations"
6436: ClearInitialRelations(occurrence5)
6437: stepName = "occurrence5.PutTransform"
6438: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6439: stepName = "helpers.AssemblyState"
6440: array127 = TypedArray("Occurrence", New Object() {occurrence5})
6441: AssemblyState(doc, array127, "second", "master", True)
6442: stepName = "helpers.CheckAssembly"
6443: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
6445: stepName = "helpers.Dependency"
6446: filename1 = Dependency("P01a")
6447: stepName = "doc.Occurrences.AddByFilename"
6448: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6449: stepName = "helpers.ClearInitialRelations"
6450: ClearInitialRelations(occurrence2)
6451: stepName = "occurrence2.PutTransform"
6452: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6453: stepName = "doc.Relations3d.AddGround"
6454: ground3 = doc.Relations3d.AddGround(occurrence2)
6455: stepName = "helpers.Dependency"
6456: filename4 = Dependency("P02a")
6457: stepName = "doc.Occurrences.AddByFilename"
6458: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6459: stepName = "helpers.ClearInitialRelations"
6460: ClearInitialRelations(occurrence5)
6461: stepName = "occurrence5.PutTransform"
6462: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6463: stepName = "helpers.AssemblyState"
6464: array128 = TypedArray("Occurrence", New Object() {occurrence5})
6465: AssemblyState(doc, array128, "second", "second", True)
6466: stepName = "helpers.CheckAssembly"
6467: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
6469: stepName = "helpers.Dependency"
6470: filename1 = Dependency("P01a")
6471: stepName = "doc.Occurrences.AddByFilename"
6472: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6473: stepName = "helpers.ClearInitialRelations"
6474: ClearInitialRelations(occurrence2)
6475: stepName = "occurrence2.PutTransform"
6476: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6477: stepName = "doc.Relations3d.AddGround"
6478: ground3 = doc.Relations3d.AddGround(occurrence2)
6479: stepName = "helpers.Dependency"
6480: filename4 = Dependency("P02a")
6481: stepName = "doc.Occurrences.AddByFilename"
6482: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6483: stepName = "helpers.ClearInitialRelations"
6484: ClearInitialRelations(occurrence5)
6485: stepName = "occurrence5.PutTransform"
6486: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6487: stepName = "helpers.AssemblyState"
6488: array129 = TypedArray("Occurrence", New Object() {occurrence5})
6489: AssemblyState(doc, array129, "View1", "Default", False)
6490: stepName = "helpers.CheckAssembly"
6491: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
6493: stepName = "helpers.Dependency"
6494: filename1 = Dependency("P01a")
6495: stepName = "doc.Occurrences.AddByFilename"
6496: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6497: stepName = "helpers.ClearInitialRelations"
6498: ClearInitialRelations(occurrence2)
6499: stepName = "occurrence2.PutTransform"
6500: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6501: stepName = "doc.Relations3d.AddGround"
6502: ground3 = doc.Relations3d.AddGround(occurrence2)
6503: stepName = "helpers.Dependency"
6504: filename4 = Dependency("P02a")
6505: stepName = "doc.Occurrences.AddByFilename"
6506: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6507: stepName = "helpers.ClearInitialRelations"
6508: ClearInitialRelations(occurrence5)
6509: stepName = "occurrence5.PutTransform"
6510: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6511: stepName = "helpers.AssemblyState"
6512: array130 = TypedArray("Occurrence", New Object() {occurrence5})
6513: AssemblyState(doc, array130, "View1", "View1", False)
6514: stepName = "helpers.CheckAssembly"
6515: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
6517: stepName = "helpers.Dependency"
6518: filename1 = Dependency("P01a")
6519: stepName = "doc.Occurrences.AddByFilename"
6520: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6521: stepName = "helpers.ClearInitialRelations"
6522: ClearInitialRelations(occurrence2)
6523: stepName = "occurrence2.PutTransform"
6524: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6525: stepName = "doc.Relations3d.AddGround"
6526: ground3 = doc.Relations3d.AddGround(occurrence2)
6527: stepName = "helpers.Dependency"
6528: filename4 = Dependency("P02a")
6529: stepName = "doc.Occurrences.AddByFilename"
6530: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6531: stepName = "helpers.ClearInitialRelations"
6532: ClearInitialRelations(occurrence5)
6533: stepName = "occurrence5.PutTransform"
6534: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6535: stepName = "helpers.ApplyAppearance"
6536: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
6537: stepName = "helpers.CheckAssembly"
6538: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
6540: stepName = "helpers.Dependency"
6541: filename1 = Dependency("P01a")
6542: stepName = "doc.Occurrences.AddByFilename"
6543: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6544: stepName = "helpers.ClearInitialRelations"
6545: ClearInitialRelations(occurrence2)
6546: stepName = "occurrence2.PutTransform"
6547: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6548: stepName = "doc.Relations3d.AddGround"
6549: ground3 = doc.Relations3d.AddGround(occurrence2)
6550: stepName = "helpers.Dependency"
6551: filename4 = Dependency("P02a")
6552: stepName = "doc.Occurrences.AddByFilename"
6553: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6554: stepName = "helpers.ClearInitialRelations"
6555: ClearInitialRelations(occurrence5)
6556: stepName = "occurrence5.PutTransform"
6557: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6558: stepName = "helpers.ApplyAppearance"
6559: ApplyAppearance(doc, occurrence2, "green", "occurrence")
6560: stepName = "helpers.CheckAssembly"
6561: CheckAssembly(doc, 2, 1, 0)
            Case "X01a"
6563: stepName = "helpers.BasePlane"
6564: plane1 = BasePlane(doc, "XY")
6565: stepName = "doc.ProfileSets.Add"
6566: ps2 = doc.ProfileSets.Add()
6567: stepName = "ps2.Profiles.Add"
6568: profile3 = ps2.Profiles.Add(plane1)
6569: stepName = "profile3.Lines2d.AddBy2Points"
6570: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
6571: stepName = "profile3.Lines2d.AddBy2Points"
6572: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
6573: stepName = "profile3.Lines2d.AddBy2Points"
6574: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
6575: stepName = "profile3.Lines2d.AddBy2Points"
6576: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6577: stepName = "profile3.Relations2d.AddKeypoint"
6578: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6579: stepName = "profile3.Relations2d.AddKeypoint"
6580: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6581: stepName = "profile3.Relations2d.AddKeypoint"
6582: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6583: stepName = "profile3.Relations2d.AddKeypoint"
6584: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6585: stepName = "profile3.Relations2d.AddFix"
6586: profile3.Relations2d.AddFix(line4)
6587: stepName = "profile3.Relations2d.AddFix"
6588: profile3.Relations2d.AddFix(line6)
6589: stepName = "profile3.Dimensions.Constraint"
6590: profile3.Dimensions.Constraint = False
6591: stepName = "profile3.Dimensions.AddLength"
6592: dimension8 = profile3.Dimensions.AddLength(line4)
6593: stepName = "profile3.Dimensions.AddLength"
6594: dimension9 = profile3.Dimensions.AddLength(line5)
6595: stepName = "profile3.Lines2d.AddBy2Points"
6596: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
6597: stepName = "profile3.Lines2d.AddBy2Points"
6598: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
6599: stepName = "profile3.Lines2d.AddBy2Points"
6600: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
6601: stepName = "profile3.Lines2d.AddBy2Points"
6602: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
6603: stepName = "profile3.Relations2d.AddKeypoint"
6604: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
6605: stepName = "profile3.Relations2d.AddKeypoint"
6606: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
6607: stepName = "profile3.Relations2d.AddKeypoint"
6608: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
6609: stepName = "profile3.Relations2d.AddKeypoint"
6610: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
6611: stepName = "profile3.Relations2d.AddFix"
6612: profile3.Relations2d.AddFix(line10)
6613: stepName = "profile3.Relations2d.AddFix"
6614: profile3.Relations2d.AddFix(line12)
6615: stepName = "profile3.Dimensions.Constraint"
6616: profile3.Dimensions.Constraint = False
6617: stepName = "profile3.Dimensions.AddLength"
6618: dimension14 = profile3.Dimensions.AddLength(line10)
6619: stepName = "profile3.Dimensions.AddLength"
6620: dimension15 = profile3.Dimensions.AddLength(line11)
6621: stepName = "profile3.End"
6622: validation16 = profile3.[End](1)
6623: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
6624: stepName = "profile3.Visible"
6625: profile3.Visible = False
6626: stepName = "helpers.BodyVolume"
6627: volume17 = BodyVolume(doc)
6628: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6629: array131 = TypedArray("Profile", New Object() {profile3})
6630: model = doc.Models.AddFiniteExtrudedProtrusion(1, array131, PlaneSide(plane1, 2, 2), 0.005)
6631: stepName = "helpers.CheckFeature"
6632: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6633: stepName = "model.ExtrudedProtrusions.Item"
6634: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
6636: stepName = "helpers.BasePlane"
6637: plane1 = BasePlane(doc, "XY")
6638: stepName = "doc.ProfileSets.Add"
6639: ps2 = doc.ProfileSets.Add()
6640: stepName = "ps2.Profiles.Add"
6641: profile3 = ps2.Profiles.Add(plane1)
6642: stepName = "profile3.Lines2d.AddBy2Points"
6643: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
6644: stepName = "profile3.Lines2d.AddBy2Points"
6645: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
6646: stepName = "profile3.Lines2d.AddBy2Points"
6647: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
6648: stepName = "profile3.Lines2d.AddBy2Points"
6649: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6650: stepName = "profile3.Relations2d.AddKeypoint"
6651: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6652: stepName = "profile3.Relations2d.AddKeypoint"
6653: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6654: stepName = "profile3.Relations2d.AddKeypoint"
6655: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6656: stepName = "profile3.Relations2d.AddKeypoint"
6657: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6658: stepName = "profile3.Relations2d.AddFix"
6659: profile3.Relations2d.AddFix(line4)
6660: stepName = "profile3.Relations2d.AddFix"
6661: profile3.Relations2d.AddFix(line6)
6662: stepName = "profile3.Dimensions.Constraint"
6663: profile3.Dimensions.Constraint = False
6664: stepName = "profile3.Dimensions.AddLength"
6665: dimension8 = profile3.Dimensions.AddLength(line4)
6666: stepName = "profile3.Dimensions.AddLength"
6667: dimension9 = profile3.Dimensions.AddLength(line5)
6668: stepName = "profile3.Lines2d.AddBy2Points"
6669: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
6670: stepName = "profile3.Lines2d.AddBy2Points"
6671: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
6672: stepName = "profile3.Lines2d.AddBy2Points"
6673: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
6674: stepName = "profile3.Lines2d.AddBy2Points"
6675: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
6676: stepName = "profile3.Relations2d.AddKeypoint"
6677: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
6678: stepName = "profile3.Relations2d.AddKeypoint"
6679: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
6680: stepName = "profile3.Relations2d.AddKeypoint"
6681: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
6682: stepName = "profile3.Relations2d.AddKeypoint"
6683: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
6684: stepName = "profile3.Relations2d.AddFix"
6685: profile3.Relations2d.AddFix(line10)
6686: stepName = "profile3.Relations2d.AddFix"
6687: profile3.Relations2d.AddFix(line12)
6688: stepName = "profile3.Dimensions.Constraint"
6689: profile3.Dimensions.Constraint = False
6690: stepName = "profile3.Dimensions.AddLength"
6691: dimension14 = profile3.Dimensions.AddLength(line10)
6692: stepName = "profile3.Dimensions.AddLength"
6693: dimension15 = profile3.Dimensions.AddLength(line11)
6694: stepName = "profile3.End"
6695: validation16 = profile3.[End](1)
6696: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
6697: stepName = "profile3.Visible"
6698: profile3.Visible = False
6699: stepName = "helpers.BodyVolume"
6700: volume17 = BodyVolume(doc)
6701: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6702: array132 = TypedArray("Profile", New Object() {profile3})
6703: model = doc.Models.AddFiniteExtrudedProtrusion(1, array132, PlaneSide(plane1, 2, 2), 0.005)
6704: stepName = "helpers.CheckFeature"
6705: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6706: stepName = "model.ExtrudedProtrusions.Item"
6707: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
6709: stepName = "helpers.BasePlane"
6710: plane1 = BasePlane(doc, "XY")
6711: stepName = "doc.ProfileSets.Add"
6712: ps2 = doc.ProfileSets.Add()
6713: stepName = "ps2.Profiles.Add"
6714: profile3 = ps2.Profiles.Add(plane1)
6715: stepName = "profile3.Lines2d.AddBy2Points"
6716: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
6717: stepName = "profile3.Lines2d.AddBy2Points"
6718: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
6719: stepName = "profile3.Lines2d.AddBy2Points"
6720: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
6721: stepName = "profile3.Lines2d.AddBy2Points"
6722: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
6723: stepName = "profile3.Relations2d.AddKeypoint"
6724: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6725: stepName = "profile3.Relations2d.AddKeypoint"
6726: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6727: stepName = "profile3.Relations2d.AddKeypoint"
6728: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6729: stepName = "profile3.Relations2d.AddKeypoint"
6730: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6731: stepName = "profile3.Relations2d.AddFix"
6732: profile3.Relations2d.AddFix(line4)
6733: stepName = "profile3.Relations2d.AddFix"
6734: profile3.Relations2d.AddFix(line6)
6735: stepName = "profile3.Dimensions.Constraint"
6736: profile3.Dimensions.Constraint = False
6737: stepName = "profile3.Dimensions.AddLength"
6738: dimension8 = profile3.Dimensions.AddLength(line4)
6739: stepName = "profile3.Dimensions.AddLength"
6740: dimension9 = profile3.Dimensions.AddLength(line5)
6741: stepName = "profile3.Circles2d.AddByCenterRadius"
6742: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
6743: stepName = "profile3.Relations2d.AddFix"
6744: profile3.Relations2d.AddFix(circle10)
6745: stepName = "profile3.Dimensions.Constraint"
6746: profile3.Dimensions.Constraint = False
6747: stepName = "profile3.Dimensions.AddCircularDiameter"
6748: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
6749: stepName = "profile3.End"
6750: validation12 = profile3.[End](1)
6751: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
6752: stepName = "profile3.Visible"
6753: profile3.Visible = False
6754: stepName = "helpers.BodyVolume"
6755: volume13 = BodyVolume(doc)
6756: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6757: array133 = TypedArray("Profile", New Object() {profile3})
6758: model = doc.Models.AddFiniteExtrudedProtrusion(1, array133, PlaneSide(plane1, 2, 2), 0.005)
6759: stepName = "helpers.CheckFeature"
6760: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6761: stepName = "model.ExtrudedProtrusions.Item"
6762: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X06a"
6764: stepName = "helpers.BasePlane"
6765: plane1 = BasePlane(doc, "XY")
6766: stepName = "doc.ProfileSets.Add"
6767: ps2 = doc.ProfileSets.Add()
6768: stepName = "ps2.Profiles.Add"
6769: profile3 = ps2.Profiles.Add(plane1)
6770: stepName = "profile3.Lines2d.AddBy2Points"
6771: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
6772: stepName = "profile3.Dimensions.Constraint"
6773: profile3.Dimensions.Constraint = False
6774: stepName = "profile3.Dimensions.AddLength"
6775: dimension5 = profile3.Dimensions.AddLength(line4)
6776: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6777: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
6778: stepName = "profile3.Dimensions.Constraint"
6779: profile3.Dimensions.Constraint = False
6780: stepName = "profile3.Dimensions.AddCircularDiameter"
6781: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
6782: stepName = "profile3.Relations2d.AddKeypoint"
6783: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
6784: stepName = "profile3.Relations2d.AddFix"
6785: profile3.Relations2d.AddFix(line4)
6786: stepName = "profile3.End"
6787: validation8 = profile3.[End](12)
6788: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
6789: stepName = "profile3.Visible"
6790: profile3.Visible = False
6791: stepName = "helpers.BodyVolume"
6792: volume9 = BodyVolume(doc)
6793: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6794: array134 = TypedArray("Profile", New Object() {profile3})
6795: model = doc.Models.AddFiniteExtrudedProtrusion(1, array134, PlaneSide(plane1, 2, 2), 0.005)
6796: stepName = "helpers.CheckFeature"
6797: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6798: stepName = "model.ExtrudedProtrusions.Item"
6799: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
6801: stepName = "helpers.BasePlane"
6802: plane1 = BasePlane(doc, "XY")
6803: stepName = "doc.ProfileSets.Add"
6804: ps2 = doc.ProfileSets.Add()
6805: stepName = "ps2.Profiles.Add"
6806: profile3 = ps2.Profiles.Add(plane1)
6807: stepName = "profile3.Lines2d.AddBy2Points"
6808: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
6809: stepName = "profile3.Dimensions.Constraint"
6810: profile3.Dimensions.Constraint = False
6811: stepName = "profile3.Dimensions.AddLength"
6812: dimension5 = profile3.Dimensions.AddLength(line4)
6813: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6814: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
6815: stepName = "profile3.Dimensions.Constraint"
6816: profile3.Dimensions.Constraint = False
6817: stepName = "profile3.Dimensions.AddCircularDiameter"
6818: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
6819: stepName = "profile3.Relations2d.AddKeypoint"
6820: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
6821: stepName = "profile3.Relations2d.AddFix"
6822: profile3.Relations2d.AddFix(line4)
6823: stepName = "profile3.End"
6824: validation8 = profile3.[End](12)
6825: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
6826: stepName = "profile3.Visible"
6827: profile3.Visible = False
6828: stepName = "helpers.BodyVolume"
6829: volume9 = BodyVolume(doc)
6830: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6831: array135 = TypedArray("Profile", New Object() {profile3})
6832: model = doc.Models.AddFiniteExtrudedProtrusion(1, array135, PlaneSide(plane1, 2, 2), 0.005)
6833: stepName = "helpers.CheckFeature"
6834: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6835: stepName = "model.ExtrudedProtrusions.Item"
6836: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
6838: stepName = "helpers.BasePlane"
6839: plane1 = BasePlane(doc, "XY")
6840: stepName = "doc.ProfileSets.Add"
6841: ps2 = doc.ProfileSets.Add()
6842: stepName = "ps2.Profiles.Add"
6843: profile3 = ps2.Profiles.Add(plane1)
6844: stepName = "profile3.Lines2d.AddBy2Points"
6845: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
6846: stepName = "profile3.Dimensions.Constraint"
6847: profile3.Dimensions.Constraint = False
6848: stepName = "profile3.Dimensions.AddLength"
6849: dimension5 = profile3.Dimensions.AddLength(line4)
6850: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6851: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
6852: stepName = "profile3.Dimensions.Constraint"
6853: profile3.Dimensions.Constraint = False
6854: stepName = "profile3.Dimensions.AddCircularDiameter"
6855: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
6856: stepName = "profile3.Lines2d.AddBy2Points"
6857: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
6858: stepName = "profile3.Dimensions.Constraint"
6859: profile3.Dimensions.Constraint = False
6860: stepName = "profile3.Dimensions.AddLength"
6861: dimension9 = profile3.Dimensions.AddLength(line8)
6862: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6863: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
6864: stepName = "profile3.Dimensions.Constraint"
6865: profile3.Dimensions.Constraint = False
6866: stepName = "profile3.Dimensions.AddCircularDiameter"
6867: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
6868: stepName = "profile3.Relations2d.AddKeypoint"
6869: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
6870: stepName = "profile3.Relations2d.AddKeypoint"
6871: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
6872: stepName = "profile3.Relations2d.AddKeypoint"
6873: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
6874: stepName = "profile3.Relations2d.AddFix"
6875: profile3.Relations2d.AddFix(line4)
6876: stepName = "profile3.End"
6877: validation12 = profile3.[End](12)
6878: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
6879: stepName = "profile3.Visible"
6880: profile3.Visible = False
6881: stepName = "helpers.BodyVolume"
6882: volume13 = BodyVolume(doc)
6883: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6884: array136 = TypedArray("Profile", New Object() {profile3})
6885: model = doc.Models.AddFiniteExtrudedProtrusion(1, array136, PlaneSide(plane1, 2, 2), 0.005)
6886: stepName = "helpers.CheckFeature"
6887: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6888: stepName = "model.ExtrudedProtrusions.Item"
6889: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
6891: stepName = "helpers.BasePlane"
6892: plane1 = BasePlane(doc, "XY")
6893: stepName = "doc.ProfileSets.Add"
6894: ps2 = doc.ProfileSets.Add()
6895: stepName = "ps2.Profiles.Add"
6896: profile3 = ps2.Profiles.Add(plane1)
6897: stepName = "profile3.Lines2d.AddBy2Points"
6898: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
6899: stepName = "profile3.Lines2d.AddBy2Points"
6900: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
6901: stepName = "profile3.Lines2d.AddBy2Points"
6902: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
6903: stepName = "profile3.Lines2d.AddBy2Points"
6904: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
6905: stepName = "profile3.Relations2d.AddKeypoint"
6906: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6907: stepName = "profile3.Relations2d.AddKeypoint"
6908: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6909: stepName = "profile3.Relations2d.AddKeypoint"
6910: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6911: stepName = "profile3.Relations2d.AddKeypoint"
6912: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6913: stepName = "profile3.Relations2d.AddFix"
6914: profile3.Relations2d.AddFix(line4)
6915: stepName = "profile3.Relations2d.AddFix"
6916: profile3.Relations2d.AddFix(line6)
6917: stepName = "profile3.Dimensions.Constraint"
6918: profile3.Dimensions.Constraint = False
6919: stepName = "profile3.Dimensions.AddLength"
6920: dimension8 = profile3.Dimensions.AddLength(line4)
6921: stepName = "profile3.Dimensions.AddLength"
6922: dimension9 = profile3.Dimensions.AddLength(line5)
6923: stepName = "profile3.Lines2d.AddBy2Points"
6924: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
6925: stepName = "line10.Construction"
6926: line10.Construction = True
6927: stepName = "profile3.Relations2d.AddFix"
6928: profile3.Relations2d.AddFix(line10)
6929: stepName = "profile3.Lines2d.AddBy2Points"
6930: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
6931: stepName = "line11.Construction"
6932: line11.Construction = True
6933: stepName = "profile3.Relations2d.AddFix"
6934: profile3.Relations2d.AddFix(line11)
6935: stepName = "profile3.End"
6936: validation12 = profile3.[End](1)
6937: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
6938: stepName = "profile3.Visible"
6939: profile3.Visible = False
6940: stepName = "helpers.BodyVolume"
6941: volume13 = BodyVolume(doc)
6942: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6943: array137 = TypedArray("Profile", New Object() {profile3})
6944: model = doc.Models.AddFiniteExtrudedProtrusion(1, array137, PlaneSide(plane1, 2, 2), 0.01)
6945: stepName = "helpers.CheckFeature"
6946: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6947: stepName = "model.ExtrudedProtrusions.Item"
6948: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
6950: stepName = "helpers.BasePlane"
6951: plane1 = BasePlane(doc, "XY")
6952: stepName = "doc.ProfileSets.Add"
6953: ps2 = doc.ProfileSets.Add()
6954: stepName = "ps2.Profiles.Add"
6955: profile3 = ps2.Profiles.Add(plane1)
6956: stepName = "profile3.Lines2d.AddBy2Points"
6957: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
6958: stepName = "profile3.Dimensions.Constraint"
6959: profile3.Dimensions.Constraint = False
6960: stepName = "profile3.Dimensions.AddLength"
6961: dimension5 = profile3.Dimensions.AddLength(line4)
6962: stepName = "profile3.Lines2d.AddBy2Points"
6963: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
6964: stepName = "profile3.Dimensions.Constraint"
6965: profile3.Dimensions.Constraint = False
6966: stepName = "profile3.Dimensions.AddLength"
6967: dimension7 = profile3.Dimensions.AddLength(line6)
6968: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6969: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
6970: stepName = "profile3.Dimensions.Constraint"
6971: profile3.Dimensions.Constraint = False
6972: stepName = "profile3.Dimensions.AddCircularDiameter"
6973: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
6974: stepName = "profile3.Lines2d.AddBy2Points"
6975: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
6976: stepName = "profile3.Dimensions.Constraint"
6977: profile3.Dimensions.Constraint = False
6978: stepName = "profile3.Dimensions.AddLength"
6979: dimension11 = profile3.Dimensions.AddLength(line10)
6980: stepName = "profile3.Lines2d.AddBy2Points"
6981: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
6982: stepName = "profile3.Dimensions.Constraint"
6983: profile3.Dimensions.Constraint = False
6984: stepName = "profile3.Dimensions.AddLength"
6985: dimension13 = profile3.Dimensions.AddLength(line12)
6986: stepName = "profile3.Relations2d.AddKeypoint"
6987: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
6988: stepName = "profile3.Relations2d.AddKeypoint"
6989: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
6990: stepName = "profile3.Relations2d.AddKeypoint"
6991: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
6992: stepName = "profile3.Relations2d.AddKeypoint"
6993: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
6994: stepName = "profile3.Relations2d.AddFix"
6995: profile3.Relations2d.AddFix(line4)
6996: stepName = "profile3.End"
6997: validation14 = profile3.[End](12)
6998: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
6999: stepName = "profile3.Visible"
7000: profile3.Visible = False
7001: stepName = "helpers.BodyVolume"
7002: volume15 = BodyVolume(doc)
7003: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7004: array138 = TypedArray("Profile", New Object() {profile3})
7005: model = doc.Models.AddFiniteExtrudedProtrusion(1, array138, PlaneSide(plane1, 2, 2), 0.01)
7006: stepName = "helpers.CheckFeature"
7007: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7008: stepName = "model.ExtrudedProtrusions.Item"
7009: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
7011: stepName = "helpers.BasePlane"
7012: plane1 = BasePlane(doc, "XY")
7013: stepName = "doc.ProfileSets.Add"
7014: ps2 = doc.ProfileSets.Add()
7015: stepName = "ps2.Profiles.Add"
7016: profile3 = ps2.Profiles.Add(plane1)
7017: stepName = "profile3.Lines2d.AddBy2Points"
7018: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7019: stepName = "profile3.Dimensions.Constraint"
7020: profile3.Dimensions.Constraint = False
7021: stepName = "profile3.Dimensions.AddLength"
7022: dimension5 = profile3.Dimensions.AddLength(line4)
7023: stepName = "profile3.Lines2d.AddBy2Points"
7024: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
7025: stepName = "profile3.Dimensions.Constraint"
7026: profile3.Dimensions.Constraint = False
7027: stepName = "profile3.Dimensions.AddLength"
7028: dimension7 = profile3.Dimensions.AddLength(line6)
7029: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7030: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
7031: stepName = "profile3.Dimensions.Constraint"
7032: profile3.Dimensions.Constraint = False
7033: stepName = "profile3.Dimensions.AddCircularDiameter"
7034: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
7035: stepName = "profile3.Lines2d.AddBy2Points"
7036: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7037: stepName = "profile3.Dimensions.Constraint"
7038: profile3.Dimensions.Constraint = False
7039: stepName = "profile3.Dimensions.AddLength"
7040: dimension11 = profile3.Dimensions.AddLength(line10)
7041: stepName = "profile3.Lines2d.AddBy2Points"
7042: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7043: stepName = "profile3.Dimensions.Constraint"
7044: profile3.Dimensions.Constraint = False
7045: stepName = "profile3.Dimensions.AddLength"
7046: dimension13 = profile3.Dimensions.AddLength(line12)
7047: stepName = "profile3.Relations2d.AddKeypoint"
7048: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7049: stepName = "profile3.Relations2d.AddKeypoint"
7050: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
7051: stepName = "profile3.Relations2d.AddKeypoint"
7052: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
7053: stepName = "profile3.Relations2d.AddKeypoint"
7054: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
7055: stepName = "profile3.Relations2d.AddFix"
7056: profile3.Relations2d.AddFix(line4)
7057: stepName = "profile3.End"
7058: validation14 = profile3.[End](12)
7059: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
7060: stepName = "profile3.Visible"
7061: profile3.Visible = False
7062: stepName = "helpers.BodyVolume"
7063: volume15 = BodyVolume(doc)
7064: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7065: array139 = TypedArray("Profile", New Object() {profile3})
7066: model = doc.Models.AddFiniteExtrudedProtrusion(1, array139, PlaneSide(plane1, 2, 2), 0.01)
7067: stepName = "helpers.CheckFeature"
7068: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7069: stepName = "model.ExtrudedProtrusions.Item"
7070: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X11a"
7072: stepName = "helpers.BasePlane"
7073: plane1 = BasePlane(doc, "XY")
7074: stepName = "doc.ProfileSets.Add"
7075: ps2 = doc.ProfileSets.Add()
7076: stepName = "ps2.Profiles.Add"
7077: profile3 = ps2.Profiles.Add(plane1)
7078: stepName = "profile3.Lines2d.AddBy2Points"
7079: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
7080: stepName = "profile3.Dimensions.Constraint"
7081: profile3.Dimensions.Constraint = False
7082: stepName = "profile3.Dimensions.AddLength"
7083: dimension5 = profile3.Dimensions.AddLength(line4)
7084: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7085: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
7086: stepName = "profile3.Dimensions.Constraint"
7087: profile3.Dimensions.Constraint = False
7088: stepName = "profile3.Dimensions.AddCircularDiameter"
7089: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
7090: stepName = "profile3.Relations2d.AddKeypoint"
7091: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
7092: stepName = "profile3.Relations2d.AddFix"
7093: profile3.Relations2d.AddFix(line4)
7094: stepName = "profile3.End"
7095: validation8 = profile3.[End](12)
7096: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7097: stepName = "profile3.Visible"
7098: profile3.Visible = False
7099: stepName = "helpers.BodyVolume"
7100: volume9 = BodyVolume(doc)
7101: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7102: array140 = TypedArray("Profile", New Object() {profile3})
7103: model = doc.Models.AddFiniteExtrudedProtrusion(1, array140, PlaneSide(plane1, 2, 2), 0.03)
7104: stepName = "helpers.CheckFeature"
7105: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7106: stepName = "model.ExtrudedProtrusions.Item"
7107: feature10 = model.ExtrudedProtrusions.Item(1)
7108: stepName = "helpers.BasePlane"
7109: plane11 = BasePlane(doc, "XZ")
7110: stepName = "doc.RefPlanes.AddParallelByDistance"
7111: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
7112: stepName = "doc.ProfileSets.Add"
7113: ps13 = doc.ProfileSets.Add()
7114: stepName = "ps13.Profiles.Add"
7115: profile14 = ps13.Profiles.Add(plane12)
7116: stepName = "profile14.Lines2d.AddBy2Points"
7117: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
7118: stepName = "profile14.Lines2d.AddBy2Points"
7119: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
7120: stepName = "profile14.Lines2d.AddBy2Points"
7121: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
7122: stepName = "profile14.Lines2d.AddBy2Points"
7123: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
7124: stepName = "profile14.Relations2d.AddKeypoint"
7125: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
7126: stepName = "profile14.Relations2d.AddKeypoint"
7127: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
7128: stepName = "profile14.Relations2d.AddKeypoint"
7129: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
7130: stepName = "profile14.Relations2d.AddKeypoint"
7131: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
7132: stepName = "profile14.Relations2d.AddFix"
7133: profile14.Relations2d.AddFix(line15)
7134: stepName = "profile14.Relations2d.AddFix"
7135: profile14.Relations2d.AddFix(line17)
7136: stepName = "profile14.Dimensions.Constraint"
7137: profile14.Dimensions.Constraint = False
7138: stepName = "profile14.Dimensions.AddLength"
7139: dimension19 = profile14.Dimensions.AddLength(line15)
7140: stepName = "profile14.Dimensions.AddLength"
7141: dimension20 = profile14.Dimensions.AddLength(line16)
7142: stepName = "profile14.End"
7143: validation21 = profile14.[End](12)
7144: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
7145: stepName = "profile14.Visible"
7146: profile14.Visible = False
7147: stepName = "helpers.FaceAt"
7148: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
7149: stepName = "helpers.BodyVolume"
7150: volume24 = BodyVolume(doc)
7151: stepName = "model.ExtrudedProtrusions.AddFromTo"
7152: feature22 = model.ExtrudedProtrusions.AddFromTo(profile14, 1, plane12, face23)
7153: stepName = "helpers.CheckFeature"
7154: CheckFeature(doc, feature22, volume24, "add", "model.ExtrudedProtrusions.AddFromTo", False)
            Case "X11b"
7156: stepName = "helpers.BasePlane"
7157: plane1 = BasePlane(doc, "XY")
7158: stepName = "doc.ProfileSets.Add"
7159: ps2 = doc.ProfileSets.Add()
7160: stepName = "ps2.Profiles.Add"
7161: profile3 = ps2.Profiles.Add(plane1)
7162: stepName = "profile3.Lines2d.AddBy2Points"
7163: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
7164: stepName = "profile3.Dimensions.Constraint"
7165: profile3.Dimensions.Constraint = False
7166: stepName = "profile3.Dimensions.AddLength"
7167: dimension5 = profile3.Dimensions.AddLength(line4)
7168: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7169: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
7170: stepName = "profile3.Dimensions.Constraint"
7171: profile3.Dimensions.Constraint = False
7172: stepName = "profile3.Dimensions.AddCircularDiameter"
7173: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
7174: stepName = "profile3.Relations2d.AddKeypoint"
7175: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
7176: stepName = "profile3.Relations2d.AddFix"
7177: profile3.Relations2d.AddFix(line4)
7178: stepName = "profile3.End"
7179: validation8 = profile3.[End](12)
7180: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7181: stepName = "profile3.Visible"
7182: profile3.Visible = False
7183: stepName = "helpers.BodyVolume"
7184: volume9 = BodyVolume(doc)
7185: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7186: array141 = TypedArray("Profile", New Object() {profile3})
7187: model = doc.Models.AddFiniteExtrudedProtrusion(1, array141, PlaneSide(plane1, 2, 2), 0.03)
7188: stepName = "helpers.CheckFeature"
7189: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7190: stepName = "model.ExtrudedProtrusions.Item"
7191: feature10 = model.ExtrudedProtrusions.Item(1)
7192: stepName = "helpers.BasePlane"
7193: plane11 = BasePlane(doc, "XZ")
7194: stepName = "doc.RefPlanes.AddParallelByDistance"
7195: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
7196: stepName = "doc.ProfileSets.Add"
7197: ps13 = doc.ProfileSets.Add()
7198: stepName = "ps13.Profiles.Add"
7199: profile14 = ps13.Profiles.Add(plane12)
7200: stepName = "profile14.Lines2d.AddBy2Points"
7201: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
7202: stepName = "profile14.Lines2d.AddBy2Points"
7203: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
7204: stepName = "profile14.Lines2d.AddBy2Points"
7205: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
7206: stepName = "profile14.Lines2d.AddBy2Points"
7207: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
7208: stepName = "profile14.Relations2d.AddKeypoint"
7209: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
7210: stepName = "profile14.Relations2d.AddKeypoint"
7211: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
7212: stepName = "profile14.Relations2d.AddKeypoint"
7213: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
7214: stepName = "profile14.Relations2d.AddKeypoint"
7215: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
7216: stepName = "profile14.Relations2d.AddFix"
7217: profile14.Relations2d.AddFix(line15)
7218: stepName = "profile14.Relations2d.AddFix"
7219: profile14.Relations2d.AddFix(line17)
7220: stepName = "profile14.Dimensions.Constraint"
7221: profile14.Dimensions.Constraint = False
7222: stepName = "profile14.Dimensions.AddLength"
7223: dimension19 = profile14.Dimensions.AddLength(line15)
7224: stepName = "profile14.Dimensions.AddLength"
7225: dimension20 = profile14.Dimensions.AddLength(line16)
7226: stepName = "profile14.End"
7227: validation21 = profile14.[End](12)
7228: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
7229: stepName = "profile14.Visible"
7230: profile14.Visible = False
7231: stepName = "helpers.FaceAt"
7232: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
7233: stepName = "helpers.BodyVolume"
7234: volume24 = BodyVolume(doc)
7235: stepName = "model.ExtrudedProtrusions.AddFromTo"
7236: feature22 = model.ExtrudedProtrusions.AddFromTo(profile14, 1, plane12, face23)
7237: stepName = "helpers.CheckFeature"
7238: CheckFeature(doc, feature22, volume24, "add", "model.ExtrudedProtrusions.AddFromTo", False)
            Case "X12a"
7240: stepName = "helpers.BasePlane"
7241: plane1 = BasePlane(doc, "XY")
7242: stepName = "doc.ProfileSets.Add"
7243: ps2 = doc.ProfileSets.Add()
7244: stepName = "ps2.Profiles.Add"
7245: profile3 = ps2.Profiles.Add(plane1)
7246: stepName = "profile3.Lines2d.AddBy2Points"
7247: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
7248: stepName = "profile3.Lines2d.AddBy2Points"
7249: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
7250: stepName = "profile3.Lines2d.AddBy2Points"
7251: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
7252: stepName = "profile3.Lines2d.AddBy2Points"
7253: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
7254: stepName = "profile3.Relations2d.AddKeypoint"
7255: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7256: stepName = "profile3.Relations2d.AddKeypoint"
7257: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7258: stepName = "profile3.Relations2d.AddKeypoint"
7259: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7260: stepName = "profile3.Relations2d.AddKeypoint"
7261: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7262: stepName = "profile3.Relations2d.AddFix"
7263: profile3.Relations2d.AddFix(line4)
7264: stepName = "profile3.Relations2d.AddFix"
7265: profile3.Relations2d.AddFix(line6)
7266: stepName = "profile3.Dimensions.Constraint"
7267: profile3.Dimensions.Constraint = False
7268: stepName = "profile3.Dimensions.AddLength"
7269: dimension8 = profile3.Dimensions.AddLength(line4)
7270: stepName = "profile3.Dimensions.AddLength"
7271: dimension9 = profile3.Dimensions.AddLength(line5)
7272: stepName = "profile3.End"
7273: validation10 = profile3.[End](12)
7274: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7275: stepName = "profile3.Visible"
7276: profile3.Visible = False
7277: stepName = "helpers.BodyVolume"
7278: volume11 = BodyVolume(doc)
7279: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7280: array142 = TypedArray("Profile", New Object() {profile3})
7281: model = doc.Models.AddFiniteExtrudedProtrusion(1, array142, PlaneSide(plane1, 2, 2), 0.005)
7282: stepName = "helpers.CheckFeature"
7283: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7284: stepName = "model.ExtrudedProtrusions.Item"
7285: feature12 = model.ExtrudedProtrusions.Item(1)
7286: stepName = "helpers.FaceAt"
7287: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
7288: stepName = "doc.RefPlanes.AddParallelByDistance"
7289: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7290: stepName = "doc.ProfileSets.Add"
7291: ps15 = doc.ProfileSets.Add()
7292: stepName = "ps15.Profiles.Add"
7293: profile16 = ps15.Profiles.Add(plane14)
7294: stepName = "profile16.Holes2d.Add"
7295: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
7296: stepName = "profile16.End"
7297: validation18 = profile16.[End](1)
7298: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
7299: stepName = "profile16.Visible"
7300: profile16.Visible = False
7301: stepName = "doc.HoleDataCollection.Add"
7302: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
7303: stepName = "helpers.BodyVolume"
7304: volume21 = BodyVolume(doc)
7305: stepName = "model.Holes.AddThroughAll"
7306: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
7307: stepName = "helpers.CheckFeature"
7308: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
7309: stepName = "helpers.BasePlane"
7310: plane22 = BasePlane(doc, "XY")
7311: stepName = "helpers.BodyVolume"
7312: volume24 = BodyVolume(doc)
7313: stepName = "model.Patterns.AddByRectangular"
7314: array143 = TypedArray("Hole", New Object() {hole20})
7315: pattern23 = model.Patterns.AddByRectangular(1, array143, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7316: stepName = "helpers.CheckFeature"
7317: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X13a"
7319: stepName = "helpers.BasePlane"
7320: plane1 = BasePlane(doc, "XZ")
7321: stepName = "doc.ProfileSets.Add"
7322: ps2 = doc.ProfileSets.Add()
7323: stepName = "ps2.Profiles.Add"
7324: profile3 = ps2.Profiles.Add(plane1)
7325: stepName = "profile3.Lines2d.AddBy2Points"
7326: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7327: stepName = "profile3.Lines2d.AddBy2Points"
7328: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
7329: stepName = "profile3.Lines2d.AddBy2Points"
7330: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
7331: stepName = "profile3.Lines2d.AddBy2Points"
7332: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7333: stepName = "profile3.Relations2d.AddKeypoint"
7334: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7335: stepName = "profile3.Relations2d.AddKeypoint"
7336: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7337: stepName = "profile3.Relations2d.AddKeypoint"
7338: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7339: stepName = "profile3.Relations2d.AddKeypoint"
7340: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7341: stepName = "profile3.Relations2d.AddFix"
7342: profile3.Relations2d.AddFix(line4)
7343: stepName = "profile3.Relations2d.AddFix"
7344: profile3.Relations2d.AddFix(line6)
7345: stepName = "profile3.Dimensions.Constraint"
7346: profile3.Dimensions.Constraint = False
7347: stepName = "profile3.Dimensions.AddLength"
7348: dimension8 = profile3.Dimensions.AddLength(line4)
7349: stepName = "profile3.Dimensions.AddLength"
7350: dimension9 = profile3.Dimensions.AddLength(line5)
7351: stepName = "profile3.End"
7352: validation10 = profile3.[End](12)
7353: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7354: stepName = "profile3.Visible"
7355: profile3.Visible = False
7356: stepName = "profile3.Lines2d.AddBy2Points"
7357: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
7358: stepName = "profile3.SetAxisOfRevolution"
7359: axis12 = profile3.SetAxisOfRevolution(axisline11)
7360: stepName = "helpers.BodyVolume"
7361: volume13 = BodyVolume(doc)
7362: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
7363: array144 = TypedArray("Profile", New Object() {profile3})
7364: model = doc.Models.AddFiniteRevolvedProtrusion(1, array144, axis12, 2, 4.71238898038469)
7365: stepName = "helpers.CheckFeature"
7366: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
7367: stepName = "model.RevolvedProtrusions.Item"
7368: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
7370: stepName = "helpers.BasePlane"
7371: plane1 = BasePlane(doc, "XZ")
7372: stepName = "doc.ProfileSets.Add"
7373: ps2 = doc.ProfileSets.Add()
7374: stepName = "ps2.Profiles.Add"
7375: profile3 = ps2.Profiles.Add(plane1)
7376: stepName = "profile3.Lines2d.AddBy2Points"
7377: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7378: stepName = "profile3.Lines2d.AddBy2Points"
7379: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
7380: stepName = "profile3.Lines2d.AddBy2Points"
7381: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
7382: stepName = "profile3.Lines2d.AddBy2Points"
7383: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7384: stepName = "profile3.Relations2d.AddKeypoint"
7385: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7386: stepName = "profile3.Relations2d.AddKeypoint"
7387: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7388: stepName = "profile3.Relations2d.AddKeypoint"
7389: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7390: stepName = "profile3.Relations2d.AddKeypoint"
7391: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7392: stepName = "profile3.Relations2d.AddFix"
7393: profile3.Relations2d.AddFix(line4)
7394: stepName = "profile3.Relations2d.AddFix"
7395: profile3.Relations2d.AddFix(line6)
7396: stepName = "profile3.Dimensions.Constraint"
7397: profile3.Dimensions.Constraint = False
7398: stepName = "profile3.Dimensions.AddLength"
7399: dimension8 = profile3.Dimensions.AddLength(line4)
7400: stepName = "profile3.Dimensions.AddLength"
7401: dimension9 = profile3.Dimensions.AddLength(line5)
7402: stepName = "profile3.End"
7403: validation10 = profile3.[End](12)
7404: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7405: stepName = "profile3.Visible"
7406: profile3.Visible = False
7407: stepName = "profile3.Lines2d.AddBy2Points"
7408: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
7409: stepName = "profile3.SetAxisOfRevolution"
7410: axis12 = profile3.SetAxisOfRevolution(axisline11)
7411: stepName = "helpers.BodyVolume"
7412: volume13 = BodyVolume(doc)
7413: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
7414: array145 = TypedArray("Profile", New Object() {profile3})
7415: model = doc.Models.AddFiniteRevolvedProtrusion(1, array145, axis12, 1, 4.71238898038469)
7416: stepName = "helpers.CheckFeature"
7417: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
7418: stepName = "model.RevolvedProtrusions.Item"
7419: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
7421: stepName = "helpers.BasePlane"
7422: plane1 = BasePlane(doc, "XY")
7423: stepName = "doc.ProfileSets.Add"
7424: ps2 = doc.ProfileSets.Add()
7425: stepName = "ps2.Profiles.Add"
7426: profile3 = ps2.Profiles.Add(plane1)
7427: stepName = "profile3.Lines2d.AddBy2Points"
7428: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7429: stepName = "profile3.Lines2d.AddBy2Points"
7430: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7431: stepName = "profile3.Lines2d.AddBy2Points"
7432: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7433: stepName = "profile3.Lines2d.AddBy2Points"
7434: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7435: stepName = "profile3.Relations2d.AddKeypoint"
7436: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7437: stepName = "profile3.Relations2d.AddKeypoint"
7438: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7439: stepName = "profile3.Relations2d.AddKeypoint"
7440: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7441: stepName = "profile3.Relations2d.AddKeypoint"
7442: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7443: stepName = "profile3.Relations2d.AddFix"
7444: profile3.Relations2d.AddFix(line4)
7445: stepName = "profile3.Relations2d.AddFix"
7446: profile3.Relations2d.AddFix(line6)
7447: stepName = "profile3.Dimensions.Constraint"
7448: profile3.Dimensions.Constraint = False
7449: stepName = "profile3.Dimensions.AddLength"
7450: dimension8 = profile3.Dimensions.AddLength(line4)
7451: stepName = "profile3.Dimensions.AddLength"
7452: dimension9 = profile3.Dimensions.AddLength(line5)
7453: stepName = "profile3.End"
7454: validation10 = profile3.[End](12)
7455: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7456: stepName = "profile3.Visible"
7457: profile3.Visible = False
7458: stepName = "helpers.BodyVolume"
7459: volume11 = BodyVolume(doc)
7460: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7461: array146 = TypedArray("Profile", New Object() {profile3})
7462: model = doc.Models.AddFiniteExtrudedProtrusion(1, array146, PlaneSide(plane1, 2, 2), 0.01)
7463: stepName = "helpers.CheckFeature"
7464: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7465: stepName = "model.ExtrudedProtrusions.Item"
7466: feature12 = model.ExtrudedProtrusions.Item(1)
7467: stepName = "helpers.FaceAt"
7468: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
7469: stepName = "doc.RefPlanes.AddParallelByDistance"
7470: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7471: stepName = "doc.ProfileSets.Add"
7472: ps15 = doc.ProfileSets.Add()
7473: stepName = "ps15.Profiles.Add"
7474: profile16 = ps15.Profiles.Add(plane14)
7475: stepName = "profile16.Lines2d.AddBy2Points"
7476: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
7477: stepName = "profile16.Lines2d.AddBy2Points"
7478: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
7479: stepName = "profile16.Lines2d.AddBy2Points"
7480: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
7481: stepName = "profile16.Lines2d.AddBy2Points"
7482: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
7483: stepName = "profile16.Relations2d.AddKeypoint"
7484: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
7485: stepName = "profile16.Relations2d.AddKeypoint"
7486: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
7487: stepName = "profile16.Relations2d.AddKeypoint"
7488: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
7489: stepName = "profile16.Relations2d.AddKeypoint"
7490: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
7491: stepName = "profile16.Relations2d.AddFix"
7492: profile16.Relations2d.AddFix(line17)
7493: stepName = "profile16.Relations2d.AddFix"
7494: profile16.Relations2d.AddFix(line19)
7495: stepName = "profile16.Dimensions.Constraint"
7496: profile16.Dimensions.Constraint = False
7497: stepName = "profile16.Dimensions.AddLength"
7498: dimension21 = profile16.Dimensions.AddLength(line17)
7499: stepName = "profile16.Dimensions.AddLength"
7500: dimension22 = profile16.Dimensions.AddLength(line18)
7501: stepName = "profile16.End"
7502: validation23 = profile16.[End](1)
7503: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
7504: stepName = "profile16.Visible"
7505: profile16.Visible = False
7506: stepName = "helpers.BodyVolume"
7507: volume25 = BodyVolume(doc)
7508: stepName = "model.ExtrudedProtrusions.AddFinite"
7509: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
7510: stepName = "helpers.CheckFeature"
7511: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
7512: stepName = "helpers.EdgeAt"
7513: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
7514: stepName = "helpers.EdgeAt"
7515: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
7516: stepName = "helpers.EdgeAt"
7517: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
7518: stepName = "helpers.EdgeAt"
7519: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
7520: stepName = "helpers.BodyVolume"
7521: volume31 = BodyVolume(doc)
7522: stepName = "model.Rounds.Add"
7523: array147 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
7524: array148 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
7525: round30 = model.Rounds.Add(4, array147, array148)
7526: stepName = "helpers.CheckFeature"
7527: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
7528: stepName = "helpers.BasePlane"
7529: plane32 = BasePlane(doc, "XZ")
7530: stepName = "helpers.BodyVolume"
7531: volume34 = BodyVolume(doc)
7532: stepName = "model.MirrorCopies.Add"
7533: array149 = TypedArray("Object", New Object() {feature24, round30})
7534: mirror33 = model.MirrorCopies.Add(plane32, 2, array149)
7535: stepName = "helpers.CheckFeature"
7536: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
7538: stepName = "helpers.BasePlane"
7539: plane1 = BasePlane(doc, "XY")
7540: stepName = "doc.ProfileSets.Add"
7541: ps2 = doc.ProfileSets.Add()
7542: stepName = "ps2.Profiles.Add"
7543: profile3 = ps2.Profiles.Add(plane1)
7544: stepName = "profile3.Lines2d.AddBy2Points"
7545: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7546: stepName = "profile3.Lines2d.AddBy2Points"
7547: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7548: stepName = "profile3.Lines2d.AddBy2Points"
7549: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7550: stepName = "profile3.Lines2d.AddBy2Points"
7551: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7552: stepName = "profile3.Relations2d.AddKeypoint"
7553: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7554: stepName = "profile3.Relations2d.AddKeypoint"
7555: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7556: stepName = "profile3.Relations2d.AddKeypoint"
7557: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7558: stepName = "profile3.Relations2d.AddKeypoint"
7559: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7560: stepName = "profile3.Relations2d.AddFix"
7561: profile3.Relations2d.AddFix(line4)
7562: stepName = "profile3.Relations2d.AddFix"
7563: profile3.Relations2d.AddFix(line6)
7564: stepName = "profile3.Dimensions.Constraint"
7565: profile3.Dimensions.Constraint = False
7566: stepName = "profile3.Dimensions.AddLength"
7567: dimension8 = profile3.Dimensions.AddLength(line4)
7568: stepName = "profile3.Dimensions.AddLength"
7569: dimension9 = profile3.Dimensions.AddLength(line5)
7570: stepName = "profile3.End"
7571: validation10 = profile3.[End](12)
7572: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7573: stepName = "profile3.Visible"
7574: profile3.Visible = False
7575: stepName = "helpers.BodyVolume"
7576: volume11 = BodyVolume(doc)
7577: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7578: array150 = TypedArray("Profile", New Object() {profile3})
7579: model = doc.Models.AddFiniteExtrudedProtrusion(1, array150, PlaneSide(plane1, 2, 2), 0.01)
7580: stepName = "helpers.CheckFeature"
7581: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7582: stepName = "model.ExtrudedProtrusions.Item"
7583: feature12 = model.ExtrudedProtrusions.Item(1)
7584: stepName = "helpers.FaceAt"
7585: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
7586: stepName = "doc.RefPlanes.AddParallelByDistance"
7587: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7588: stepName = "doc.ProfileSets.Add"
7589: ps15 = doc.ProfileSets.Add()
7590: stepName = "ps15.Profiles.Add"
7591: profile16 = ps15.Profiles.Add(plane14)
7592: stepName = "profile16.Lines2d.AddBy2Points"
7593: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
7594: stepName = "profile16.Lines2d.AddBy2Points"
7595: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
7596: stepName = "profile16.Lines2d.AddBy2Points"
7597: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
7598: stepName = "profile16.Lines2d.AddBy2Points"
7599: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
7600: stepName = "profile16.Relations2d.AddKeypoint"
7601: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
7602: stepName = "profile16.Relations2d.AddKeypoint"
7603: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
7604: stepName = "profile16.Relations2d.AddKeypoint"
7605: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
7606: stepName = "profile16.Relations2d.AddKeypoint"
7607: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
7608: stepName = "profile16.Relations2d.AddFix"
7609: profile16.Relations2d.AddFix(line17)
7610: stepName = "profile16.Relations2d.AddFix"
7611: profile16.Relations2d.AddFix(line19)
7612: stepName = "profile16.Dimensions.Constraint"
7613: profile16.Dimensions.Constraint = False
7614: stepName = "profile16.Dimensions.AddLength"
7615: dimension21 = profile16.Dimensions.AddLength(line17)
7616: stepName = "profile16.Dimensions.AddLength"
7617: dimension22 = profile16.Dimensions.AddLength(line18)
7618: stepName = "profile16.End"
7619: validation23 = profile16.[End](1)
7620: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
7621: stepName = "profile16.Visible"
7622: profile16.Visible = False
7623: stepName = "helpers.BodyVolume"
7624: volume25 = BodyVolume(doc)
7625: stepName = "model.ExtrudedProtrusions.AddFinite"
7626: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
7627: stepName = "helpers.CheckFeature"
7628: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
7629: stepName = "helpers.EdgeAt"
7630: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
7631: stepName = "helpers.EdgeAt"
7632: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
7633: stepName = "helpers.EdgeAt"
7634: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
7635: stepName = "helpers.EdgeAt"
7636: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
7637: stepName = "helpers.BodyVolume"
7638: volume31 = BodyVolume(doc)
7639: stepName = "model.Rounds.Add"
7640: array151 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
7641: array152 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
7642: round30 = model.Rounds.Add(4, array151, array152)
7643: stepName = "helpers.CheckFeature"
7644: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
7645: stepName = "helpers.BasePlane"
7646: plane32 = BasePlane(doc, "XZ")
7647: stepName = "helpers.BodyVolume"
7648: volume34 = BodyVolume(doc)
7649: stepName = "model.MirrorCopies.Add"
7650: array153 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
7651: mirror33 = model.MirrorCopies.Add(plane32, 1, array153)
7652: stepName = "helpers.CheckFeature"
7653: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
7655: stepName = "helpers.BasePlane"
7656: plane1 = BasePlane(doc, "XY")
7657: stepName = "doc.ProfileSets.Add"
7658: ps2 = doc.ProfileSets.Add()
7659: stepName = "ps2.Profiles.Add"
7660: profile3 = ps2.Profiles.Add(plane1)
7661: stepName = "profile3.Lines2d.AddBy2Points"
7662: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7663: stepName = "profile3.Lines2d.AddBy2Points"
7664: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7665: stepName = "profile3.Lines2d.AddBy2Points"
7666: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7667: stepName = "profile3.Lines2d.AddBy2Points"
7668: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7669: stepName = "profile3.Relations2d.AddKeypoint"
7670: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7671: stepName = "profile3.Relations2d.AddKeypoint"
7672: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7673: stepName = "profile3.Relations2d.AddKeypoint"
7674: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7675: stepName = "profile3.Relations2d.AddKeypoint"
7676: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7677: stepName = "profile3.Relations2d.AddFix"
7678: profile3.Relations2d.AddFix(line4)
7679: stepName = "profile3.Relations2d.AddFix"
7680: profile3.Relations2d.AddFix(line6)
7681: stepName = "profile3.Dimensions.Constraint"
7682: profile3.Dimensions.Constraint = False
7683: stepName = "profile3.Dimensions.AddLength"
7684: dimension8 = profile3.Dimensions.AddLength(line4)
7685: stepName = "profile3.Dimensions.AddLength"
7686: dimension9 = profile3.Dimensions.AddLength(line5)
7687: stepName = "profile3.End"
7688: validation10 = profile3.[End](12)
7689: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7690: stepName = "profile3.Visible"
7691: profile3.Visible = False
7692: stepName = "helpers.BodyVolume"
7693: volume11 = BodyVolume(doc)
7694: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7695: array154 = TypedArray("Profile", New Object() {profile3})
7696: model = doc.Models.AddFiniteExtrudedProtrusion(1, array154, PlaneSide(plane1, 2, 2), 0.01)
7697: stepName = "helpers.CheckFeature"
7698: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7699: stepName = "model.ExtrudedProtrusions.Item"
7700: feature12 = model.ExtrudedProtrusions.Item(1)
7701: stepName = "helpers.EdgeAt"
7702: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
7703: stepName = "helpers.BodyVolume"
7704: volume15 = BodyVolume(doc)
7705: stepName = "model.Chamfers.AddEqualSetback"
7706: array155 = TypedArray("Edge", New Object() {edge13})
7707: chamfer14 = model.Chamfers.AddEqualSetback(1, array155, 0.001)
7708: stepName = "helpers.CheckFeature"
7709: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
7710: stepName = "helpers.EdgeAt"
7711: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
7712: stepName = "helpers.BodyVolume"
7713: volume18 = BodyVolume(doc)
7714: stepName = "model.Rounds.Add"
7715: array156 = TypedArray("Edge", New Object() {edge16})
7716: array157 = TypedArray("Double", New Object() {0.002})
7717: round17 = model.Rounds.Add(1, array156, array157)
7718: stepName = "helpers.CheckFeature"
7719: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
7721: stepName = "helpers.BasePlane"
7722: plane1 = BasePlane(doc, "XY")
7723: stepName = "doc.ProfileSets.Add"
7724: ps2 = doc.ProfileSets.Add()
7725: stepName = "ps2.Profiles.Add"
7726: profile3 = ps2.Profiles.Add(plane1)
7727: stepName = "profile3.Lines2d.AddBy2Points"
7728: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7729: stepName = "profile3.Lines2d.AddBy2Points"
7730: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7731: stepName = "profile3.Lines2d.AddBy2Points"
7732: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7733: stepName = "profile3.Lines2d.AddBy2Points"
7734: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7735: stepName = "profile3.Relations2d.AddKeypoint"
7736: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7737: stepName = "profile3.Relations2d.AddKeypoint"
7738: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7739: stepName = "profile3.Relations2d.AddKeypoint"
7740: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7741: stepName = "profile3.Relations2d.AddKeypoint"
7742: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7743: stepName = "profile3.Relations2d.AddFix"
7744: profile3.Relations2d.AddFix(line4)
7745: stepName = "profile3.Relations2d.AddFix"
7746: profile3.Relations2d.AddFix(line6)
7747: stepName = "profile3.Dimensions.Constraint"
7748: profile3.Dimensions.Constraint = False
7749: stepName = "profile3.Dimensions.AddLength"
7750: dimension8 = profile3.Dimensions.AddLength(line4)
7751: stepName = "profile3.Dimensions.AddLength"
7752: dimension9 = profile3.Dimensions.AddLength(line5)
7753: stepName = "profile3.End"
7754: validation10 = profile3.[End](12)
7755: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7756: stepName = "profile3.Visible"
7757: profile3.Visible = False
7758: stepName = "helpers.BodyVolume"
7759: volume11 = BodyVolume(doc)
7760: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7761: array158 = TypedArray("Profile", New Object() {profile3})
7762: model = doc.Models.AddFiniteExtrudedProtrusion(1, array158, PlaneSide(plane1, 2, 2), 0.01)
7763: stepName = "helpers.CheckFeature"
7764: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7765: stepName = "model.ExtrudedProtrusions.Item"
7766: feature12 = model.ExtrudedProtrusions.Item(1)
7767: stepName = "helpers.EdgeAt"
7768: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
7769: stepName = "helpers.BodyVolume"
7770: volume15 = BodyVolume(doc)
7771: stepName = "model.Rounds.Add"
7772: array159 = TypedArray("Edge", New Object() {edge13})
7773: array160 = TypedArray("Double", New Object() {0.002})
7774: round14 = model.Rounds.Add(1, array159, array160)
7775: stepName = "helpers.CheckFeature"
7776: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
7778: stepName = "helpers.BasePlane"
7779: plane1 = BasePlane(doc, "XY")
7780: stepName = "doc.RefPlanes.AddParallelByDistance"
7781: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
7782: stepName = "helpers.BasePlane"
7783: plane3 = BasePlane(doc, "XY")
7784: stepName = "doc.RefPlanes.AddParallelByDistance"
7785: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
7786: stepName = "helpers.BasePlane"
7787: plane5 = BasePlane(doc, "XY")
7788: stepName = "doc.ProfileSets.Add"
7789: ps6 = doc.ProfileSets.Add()
7790: stepName = "ps6.Profiles.Add"
7791: profile7 = ps6.Profiles.Add(plane5)
7792: stepName = "profile7.Lines2d.AddBy2Points"
7793: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
7794: stepName = "profile7.Lines2d.AddBy2Points"
7795: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
7796: stepName = "profile7.Lines2d.AddBy2Points"
7797: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
7798: stepName = "profile7.Lines2d.AddBy2Points"
7799: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
7800: stepName = "profile7.Relations2d.AddKeypoint"
7801: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
7802: stepName = "profile7.Relations2d.AddKeypoint"
7803: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
7804: stepName = "profile7.Relations2d.AddKeypoint"
7805: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
7806: stepName = "profile7.Relations2d.AddKeypoint"
7807: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
7808: stepName = "profile7.Relations2d.AddFix"
7809: profile7.Relations2d.AddFix(line8)
7810: stepName = "profile7.Relations2d.AddFix"
7811: profile7.Relations2d.AddFix(line10)
7812: stepName = "profile7.Dimensions.Constraint"
7813: profile7.Dimensions.Constraint = False
7814: stepName = "profile7.Dimensions.AddLength"
7815: dimension12 = profile7.Dimensions.AddLength(line8)
7816: stepName = "profile7.Dimensions.AddLength"
7817: dimension13 = profile7.Dimensions.AddLength(line9)
7818: stepName = "profile7.End"
7819: validation14 = profile7.[End](12)
7820: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
7821: stepName = "profile7.Visible"
7822: profile7.Visible = False
7823: stepName = "helpers.BodyVolume"
7824: volume15 = BodyVolume(doc)
7825: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7826: array161 = TypedArray("Profile", New Object() {profile7})
7827: model = doc.Models.AddFiniteExtrudedProtrusion(1, array161, PlaneSide(plane5, 2, 2), 0.01)
7828: stepName = "helpers.CheckFeature"
7829: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7830: stepName = "model.ExtrudedProtrusions.Item"
7831: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
7833: stepName = "helpers.BasePlane"
7834: plane1 = BasePlane(doc, "XY")
7835: stepName = "doc.RefPlanes.AddParallelByDistance"
7836: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
7837: stepName = "helpers.BasePlane"
7838: plane3 = BasePlane(doc, "XY")
7839: stepName = "doc.RefPlanes.AddParallelByDistance"
7840: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
7841: stepName = "helpers.BasePlane"
7842: plane5 = BasePlane(doc, "XY")
7843: stepName = "doc.ProfileSets.Add"
7844: ps6 = doc.ProfileSets.Add()
7845: stepName = "ps6.Profiles.Add"
7846: profile7 = ps6.Profiles.Add(plane5)
7847: stepName = "profile7.Lines2d.AddBy2Points"
7848: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
7849: stepName = "profile7.Lines2d.AddBy2Points"
7850: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
7851: stepName = "profile7.Lines2d.AddBy2Points"
7852: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
7853: stepName = "profile7.Lines2d.AddBy2Points"
7854: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
7855: stepName = "profile7.Relations2d.AddKeypoint"
7856: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
7857: stepName = "profile7.Relations2d.AddKeypoint"
7858: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
7859: stepName = "profile7.Relations2d.AddKeypoint"
7860: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
7861: stepName = "profile7.Relations2d.AddKeypoint"
7862: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
7863: stepName = "profile7.Relations2d.AddFix"
7864: profile7.Relations2d.AddFix(line8)
7865: stepName = "profile7.Relations2d.AddFix"
7866: profile7.Relations2d.AddFix(line10)
7867: stepName = "profile7.Dimensions.Constraint"
7868: profile7.Dimensions.Constraint = False
7869: stepName = "profile7.Dimensions.AddLength"
7870: dimension12 = profile7.Dimensions.AddLength(line8)
7871: stepName = "profile7.Dimensions.AddLength"
7872: dimension13 = profile7.Dimensions.AddLength(line9)
7873: stepName = "profile7.End"
7874: validation14 = profile7.[End](12)
7875: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
7876: stepName = "profile7.Visible"
7877: profile7.Visible = False
7878: stepName = "helpers.BodyVolume"
7879: volume15 = BodyVolume(doc)
7880: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7881: array162 = TypedArray("Profile", New Object() {profile7})
7882: model = doc.Models.AddFiniteExtrudedProtrusion(1, array162, PlaneSide(plane5, 2, 3), 0.01)
7883: stepName = "helpers.CheckFeature"
7884: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7885: stepName = "model.ExtrudedProtrusions.Item"
7886: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E02b"
7888: stepName = "helpers.BasePlane"
7889: plane1 = BasePlane(doc, "XY")
7890: stepName = "doc.ProfileSets.Add"
7891: ps2 = doc.ProfileSets.Add()
7892: stepName = "ps2.Profiles.Add"
7893: profile3 = ps2.Profiles.Add(plane1)
7894: stepName = "profile3.Lines2d.AddBy2Points"
7895: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7896: stepName = "profile3.Lines2d.AddBy2Points"
7897: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7898: stepName = "profile3.Lines2d.AddBy2Points"
7899: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7900: stepName = "profile3.Lines2d.AddBy2Points"
7901: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7902: stepName = "profile3.Relations2d.AddKeypoint"
7903: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7904: stepName = "profile3.Relations2d.AddKeypoint"
7905: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7906: stepName = "profile3.Relations2d.AddKeypoint"
7907: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7908: stepName = "profile3.Relations2d.AddKeypoint"
7909: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7910: stepName = "profile3.Relations2d.AddFix"
7911: profile3.Relations2d.AddFix(line4)
7912: stepName = "profile3.Relations2d.AddFix"
7913: profile3.Relations2d.AddFix(line6)
7914: stepName = "profile3.Dimensions.Constraint"
7915: profile3.Dimensions.Constraint = False
7916: stepName = "profile3.Dimensions.AddLength"
7917: dimension8 = profile3.Dimensions.AddLength(line4)
7918: stepName = "profile3.Dimensions.AddLength"
7919: dimension9 = profile3.Dimensions.AddLength(line5)
7920: stepName = "profile3.End"
7921: validation10 = profile3.[End](12)
7922: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7923: stepName = "profile3.Visible"
7924: profile3.Visible = False
7925: stepName = "helpers.BodyVolume"
7926: volume11 = BodyVolume(doc)
7927: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7928: array163 = TypedArray("Profile", New Object() {profile3})
7929: model = doc.Models.AddFiniteExtrudedProtrusion(1, array163, PlaneSide(plane1, 2, 2), 0.01)
7930: stepName = "helpers.CheckFeature"
7931: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7932: stepName = "model.ExtrudedProtrusions.Item"
7933: feature12 = model.ExtrudedProtrusions.Item(1)
7934: stepName = "helpers.BasePlane"
7935: plane13 = BasePlane(doc, "XY")
7936: stepName = "doc.ProfileSets.Add"
7937: ps14 = doc.ProfileSets.Add()
7938: stepName = "ps14.Profiles.Add"
7939: profile15 = ps14.Profiles.Add(plane13)
7940: stepName = "profile15.Circles2d.AddByCenterRadius"
7941: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
7942: stepName = "profile15.Relations2d.AddFix"
7943: profile15.Relations2d.AddFix(circle16)
7944: stepName = "profile15.Dimensions.Constraint"
7945: profile15.Dimensions.Constraint = False
7946: stepName = "profile15.Dimensions.AddCircularDiameter"
7947: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
7948: stepName = "profile15.End"
7949: validation18 = profile15.[End](12)
7950: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
7951: stepName = "profile15.Visible"
7952: profile15.Visible = False
7953: stepName = "helpers.BodyVolume"
7954: volume20 = BodyVolume(doc)
7955: stepName = "model.ExtrudedProtrusions.AddFinite"
7956: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
7957: stepName = "helpers.CheckFeature"
7958: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
7960: stepName = "helpers.BasePlane"
7961: plane1 = BasePlane(doc, "XY")
7962: stepName = "doc.ProfileSets.Add"
7963: ps2 = doc.ProfileSets.Add()
7964: stepName = "ps2.Profiles.Add"
7965: profile3 = ps2.Profiles.Add(plane1)
7966: stepName = "profile3.Lines2d.AddBy2Points"
7967: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7968: stepName = "profile3.Lines2d.AddBy2Points"
7969: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7970: stepName = "profile3.Lines2d.AddBy2Points"
7971: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7972: stepName = "profile3.Lines2d.AddBy2Points"
7973: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7974: stepName = "profile3.Relations2d.AddKeypoint"
7975: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7976: stepName = "profile3.Relations2d.AddKeypoint"
7977: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7978: stepName = "profile3.Relations2d.AddKeypoint"
7979: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7980: stepName = "profile3.Relations2d.AddKeypoint"
7981: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7982: stepName = "profile3.Relations2d.AddFix"
7983: profile3.Relations2d.AddFix(line4)
7984: stepName = "profile3.Relations2d.AddFix"
7985: profile3.Relations2d.AddFix(line6)
7986: stepName = "profile3.Dimensions.Constraint"
7987: profile3.Dimensions.Constraint = False
7988: stepName = "profile3.Dimensions.AddLength"
7989: dimension8 = profile3.Dimensions.AddLength(line4)
7990: stepName = "profile3.Dimensions.AddLength"
7991: dimension9 = profile3.Dimensions.AddLength(line5)
7992: stepName = "profile3.End"
7993: validation10 = profile3.[End](12)
7994: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7995: stepName = "profile3.Visible"
7996: profile3.Visible = False
7997: stepName = "helpers.BodyVolume"
7998: volume11 = BodyVolume(doc)
7999: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8000: array164 = TypedArray("Profile", New Object() {profile3})
8001: model = doc.Models.AddFiniteExtrudedProtrusion(1, array164, PlaneSide(plane1, 2, 2), 0.01)
8002: stepName = "helpers.CheckFeature"
8003: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8004: stepName = "model.ExtrudedProtrusions.Item"
8005: feature12 = model.ExtrudedProtrusions.Item(1)
8006: stepName = "helpers.BasePlane"
8007: plane13 = BasePlane(doc, "XY")
8008: stepName = "doc.ProfileSets.Add"
8009: ps14 = doc.ProfileSets.Add()
8010: stepName = "ps14.Profiles.Add"
8011: profile15 = ps14.Profiles.Add(plane13)
8012: stepName = "profile15.Circles2d.AddByCenterRadius"
8013: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
8014: stepName = "profile15.Relations2d.AddFix"
8015: profile15.Relations2d.AddFix(circle16)
8016: stepName = "profile15.Dimensions.Constraint"
8017: profile15.Dimensions.Constraint = False
8018: stepName = "profile15.Dimensions.AddCircularDiameter"
8019: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
8020: stepName = "profile15.End"
8021: validation18 = profile15.[End](12)
8022: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8023: stepName = "profile15.Visible"
8024: profile15.Visible = False
8025: stepName = "helpers.BodyVolume"
8026: volume20 = BodyVolume(doc)
8027: stepName = "model.ExtrudedCutouts.AddFinite"
8028: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
8029: stepName = "helpers.CheckFeature"
8030: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02e"
8032: stepName = "helpers.BasePlane"
8033: plane1 = BasePlane(doc, "XY")
8034: stepName = "doc.ProfileSets.Add"
8035: ps2 = doc.ProfileSets.Add()
8036: stepName = "ps2.Profiles.Add"
8037: profile3 = ps2.Profiles.Add(plane1)
8038: stepName = "profile3.Lines2d.AddBy2Points"
8039: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8040: stepName = "profile3.Lines2d.AddBy2Points"
8041: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8042: stepName = "profile3.Lines2d.AddBy2Points"
8043: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8044: stepName = "profile3.Lines2d.AddBy2Points"
8045: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8046: stepName = "profile3.Relations2d.AddKeypoint"
8047: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8048: stepName = "profile3.Relations2d.AddKeypoint"
8049: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8050: stepName = "profile3.Relations2d.AddKeypoint"
8051: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8052: stepName = "profile3.Relations2d.AddKeypoint"
8053: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8054: stepName = "profile3.Relations2d.AddFix"
8055: profile3.Relations2d.AddFix(line4)
8056: stepName = "profile3.Relations2d.AddFix"
8057: profile3.Relations2d.AddFix(line6)
8058: stepName = "profile3.Dimensions.Constraint"
8059: profile3.Dimensions.Constraint = False
8060: stepName = "profile3.Dimensions.AddLength"
8061: dimension8 = profile3.Dimensions.AddLength(line4)
8062: stepName = "profile3.Dimensions.AddLength"
8063: dimension9 = profile3.Dimensions.AddLength(line5)
8064: stepName = "profile3.End"
8065: validation10 = profile3.[End](12)
8066: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8067: stepName = "profile3.Visible"
8068: profile3.Visible = False
8069: stepName = "helpers.BodyVolume"
8070: volume11 = BodyVolume(doc)
8071: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8072: array165 = TypedArray("Profile", New Object() {profile3})
8073: model = doc.Models.AddFiniteExtrudedProtrusion(1, array165, PlaneSide(plane1, 2, 2), 0.01)
8074: stepName = "helpers.CheckFeature"
8075: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8076: stepName = "model.ExtrudedProtrusions.Item"
8077: feature12 = model.ExtrudedProtrusions.Item(1)
8078: stepName = "helpers.BasePlane"
8079: plane13 = BasePlane(doc, "XY")
8080: stepName = "doc.ProfileSets.Add"
8081: ps14 = doc.ProfileSets.Add()
8082: stepName = "ps14.Profiles.Add"
8083: profile15 = ps14.Profiles.Add(plane13)
8084: stepName = "profile15.Circles2d.AddByCenterRadius"
8085: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
8086: stepName = "profile15.Relations2d.AddFix"
8087: profile15.Relations2d.AddFix(circle16)
8088: stepName = "profile15.Dimensions.Constraint"
8089: profile15.Dimensions.Constraint = False
8090: stepName = "profile15.Dimensions.AddCircularDiameter"
8091: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
8092: stepName = "profile15.End"
8093: validation18 = profile15.[End](12)
8094: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8095: stepName = "profile15.Visible"
8096: profile15.Visible = False
8097: stepName = "helpers.BodyVolume"
8098: volume20 = BodyVolume(doc)
8099: stepName = "model.ExtrudedCutouts.AddThroughAll"
8100: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
8101: stepName = "helpers.CheckFeature"
8102: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "D04a"
8104: stepName = "helpers.BasePlane"
8105: plane1 = BasePlane(doc, "XZ")
8106: stepName = "doc.ProfileSets.Add"
8107: ps2 = doc.ProfileSets.Add()
8108: stepName = "ps2.Profiles.Add"
8109: profile3 = ps2.Profiles.Add(plane1)
8110: stepName = "profile3.Lines2d.AddBy2Points"
8111: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
8112: stepName = "profile3.Dimensions.Constraint"
8113: profile3.Dimensions.Constraint = False
8114: stepName = "profile3.Dimensions.AddLength"
8115: dimension5 = profile3.Dimensions.AddLength(line4)
8116: stepName = "profile3.Lines2d.AddBy2Points"
8117: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
8118: stepName = "profile3.Dimensions.Constraint"
8119: profile3.Dimensions.Constraint = False
8120: stepName = "profile3.Dimensions.AddLength"
8121: dimension7 = profile3.Dimensions.AddLength(line6)
8122: stepName = "profile3.Lines2d.AddBy2Points"
8123: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
8124: stepName = "profile3.Dimensions.Constraint"
8125: profile3.Dimensions.Constraint = False
8126: stepName = "profile3.Dimensions.AddLength"
8127: dimension9 = profile3.Dimensions.AddLength(line8)
8128: stepName = "profile3.Lines2d.AddBy2Points"
8129: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
8130: stepName = "profile3.Dimensions.Constraint"
8131: profile3.Dimensions.Constraint = False
8132: stepName = "profile3.Dimensions.AddLength"
8133: dimension11 = profile3.Dimensions.AddLength(line10)
8134: stepName = "profile3.Lines2d.AddBy2Points"
8135: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
8136: stepName = "profile3.Dimensions.Constraint"
8137: profile3.Dimensions.Constraint = False
8138: stepName = "profile3.Dimensions.AddLength"
8139: dimension13 = profile3.Dimensions.AddLength(line12)
8140: stepName = "profile3.Lines2d.AddBy2Points"
8141: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8142: stepName = "profile3.Dimensions.Constraint"
8143: profile3.Dimensions.Constraint = False
8144: stepName = "profile3.Dimensions.AddLength"
8145: dimension15 = profile3.Dimensions.AddLength(line14)
8146: stepName = "profile3.Relations2d.AddKeypoint"
8147: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8148: stepName = "profile3.Relations2d.AddKeypoint"
8149: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
8150: stepName = "profile3.Relations2d.AddKeypoint"
8151: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
8152: stepName = "profile3.Relations2d.AddKeypoint"
8153: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8154: stepName = "profile3.Relations2d.AddKeypoint"
8155: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
8156: stepName = "profile3.Relations2d.AddFix"
8157: profile3.Relations2d.AddFix(line4)
8158: stepName = "profile3.End"
8159: validation16 = profile3.[End](12)
8160: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
8161: stepName = "profile3.Visible"
8162: profile3.Visible = False
8163: stepName = "helpers.BodyVolume"
8164: volume17 = BodyVolume(doc)
8165: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8166: array166 = TypedArray("Profile", New Object() {profile3})
8167: model = doc.Models.AddFiniteExtrudedProtrusion(1, array166, PlaneSide(plane1, 1, 2), 0.03)
8168: stepName = "helpers.CheckFeature"
8169: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8170: stepName = "model.ExtrudedProtrusions.Item"
8171: feature18 = model.ExtrudedProtrusions.Item(1)
8172: stepName = "helpers.FaceAt"
8173: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
8174: stepName = "doc.RefPlanes.AddParallelByDistance"
8175: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8176: stepName = "doc.ProfileSets.Add"
8177: ps21 = doc.ProfileSets.Add()
8178: stepName = "ps21.Profiles.Add"
8179: profile22 = ps21.Profiles.Add(plane20)
8180: stepName = "profile22.Holes2d.Add"
8181: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
8182: stepName = "profile22.End"
8183: validation24 = profile22.[End](1)
8184: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
8185: stepName = "profile22.Visible"
8186: profile22.Visible = False
8187: stepName = "doc.HoleDataCollection.Add"
8188: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
8189: stepName = "helpers.BodyVolume"
8190: volume27 = BodyVolume(doc)
8191: stepName = "model.Holes.AddThroughAll"
8192: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
8193: stepName = "helpers.CheckFeature"
8194: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D06a"
8196: stepName = "helpers.BasePlane"
8197: plane1 = BasePlane(doc, "XY")
8198: stepName = "doc.ProfileSets.Add"
8199: ps2 = doc.ProfileSets.Add()
8200: stepName = "ps2.Profiles.Add"
8201: profile3 = ps2.Profiles.Add(plane1)
8202: stepName = "profile3.Lines2d.AddBy2Points"
8203: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
8204: stepName = "profile3.Dimensions.Constraint"
8205: profile3.Dimensions.Constraint = False
8206: stepName = "profile3.Dimensions.AddLength"
8207: dimension5 = profile3.Dimensions.AddLength(line4)
8208: stepName = "profile3.Lines2d.AddBy2Points"
8209: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
8210: stepName = "profile3.Dimensions.Constraint"
8211: profile3.Dimensions.Constraint = False
8212: stepName = "profile3.Dimensions.AddLength"
8213: dimension7 = profile3.Dimensions.AddLength(line6)
8214: stepName = "profile3.Lines2d.AddBy2Points"
8215: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
8216: stepName = "profile3.Dimensions.Constraint"
8217: profile3.Dimensions.Constraint = False
8218: stepName = "profile3.Dimensions.AddLength"
8219: dimension9 = profile3.Dimensions.AddLength(line8)
8220: stepName = "profile3.Lines2d.AddBy2Points"
8221: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
8222: stepName = "profile3.Dimensions.Constraint"
8223: profile3.Dimensions.Constraint = False
8224: stepName = "profile3.Dimensions.AddLength"
8225: dimension11 = profile3.Dimensions.AddLength(line10)
8226: stepName = "profile3.Lines2d.AddBy2Points"
8227: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8228: stepName = "profile3.Dimensions.Constraint"
8229: profile3.Dimensions.Constraint = False
8230: stepName = "profile3.Dimensions.AddLength"
8231: dimension13 = profile3.Dimensions.AddLength(line12)
8232: stepName = "profile3.Relations2d.AddKeypoint"
8233: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8234: stepName = "profile3.Relations2d.AddKeypoint"
8235: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
8236: stepName = "profile3.Relations2d.AddKeypoint"
8237: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
8238: stepName = "profile3.Relations2d.AddKeypoint"
8239: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8240: stepName = "profile3.Relations2d.AddFix"
8241: profile3.Relations2d.AddFix(line4)
8242: stepName = "profile3.End"
8243: validation14 = profile3.[End](12)
8244: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
8245: stepName = "profile3.Visible"
8246: profile3.Visible = False
8247: stepName = "helpers.BodyVolume"
8248: volume15 = BodyVolume(doc)
8249: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8250: array167 = TypedArray("Profile", New Object() {profile3})
8251: model = doc.Models.AddFiniteExtrudedProtrusion(1, array167, PlaneSide(plane1, 2, 2), 0.01)
8252: stepName = "helpers.CheckFeature"
8253: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8254: stepName = "model.ExtrudedProtrusions.Item"
8255: feature16 = model.ExtrudedProtrusions.Item(1)
8256: stepName = "helpers.FaceAt"
8257: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
8258: stepName = "doc.RefPlanes.AddParallelByDistance"
8259: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8260: stepName = "doc.ProfileSets.Add"
8261: ps19 = doc.ProfileSets.Add()
8262: stepName = "ps19.Profiles.Add"
8263: profile20 = ps19.Profiles.Add(plane18)
8264: stepName = "profile20.Holes2d.Add"
8265: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
8266: stepName = "profile20.End"
8267: validation22 = profile20.[End](1)
8268: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
8269: stepName = "profile20.Visible"
8270: profile20.Visible = False
8271: stepName = "doc.HoleDataCollection.Add"
8272: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
8273: stepName = "helpers.BodyVolume"
8274: volume25 = BodyVolume(doc)
8275: stepName = "model.Holes.AddThroughAll"
8276: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
8277: stepName = "helpers.CheckFeature"
8278: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case Else
8280: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
8283: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
8284: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
8295: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
8298: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
8299: If Cache.ContainsKey(name) Then Return Cache(name)
8300: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
8301: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
8303: Return result
    End Function
End Class

'@
Add-Type -TypeDefinition $source -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll'
$designs = @'
[{"id":"P01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"P02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":62831.85,"bbox":[[-30,-30,0],[30,30,40]]}},{"id":"P02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":47123.89,"bbox":[[null,null,0],[null,null,40]],"hints":[{"bbox":[[null,null,-40],[null,null,0]],"text":"It sits below the XY plane (upside down). Fig. 2 shows how to keep it above."}]}},{"id":"P03a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5803.65,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P03b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5671.7,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5991.42,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P04c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5982.83,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5961.36,"text":"Both edges look like R3, so it was probably made from P04b. Open P04a (R2), add the second edge to the same fillet, and Save As P04c."}]}},{"id":"P04d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"How the radius changes between the two ends is up to the app, so we compare the volume by hand (about 5990.7 mm\u00b3 if the radius grows evenly from R1 at the bottom to R3 at the top)."}},{"id":"P04e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":null,"bbox":[[-10,-15,0],[10,15,10]],"manual":"By symmetry, the evenly varying fillet has the same volume as P04d (about 5990.7 mm\u00b3), so we compare the volume by hand."}},{"id":"P05a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5990,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5977.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P05c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05d","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip swaps the 1 and the 2 between the faces, so its numbers match your P05c on purpose; we check by hand that the 2 is on the other face. P05d must not be the same as P05c.","hints":[{"volume":5960,"text":"Both distances look like 2. Distance 1 is 1, Distance 2 is 2."}]}},{"id":"P05e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P05f","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5976.91,"bbox":[[-10,-15,0],[10,15,10]],"manual":"Flip moves the 2 to the other face, so its numbers match your P05e on purpose; we check by hand that the 2 runs along the other face. P05f must not be the same as P05e.","hints":[{"volume":5930.72,"text":"The cut is 2 \u00d7 3.46, not 2 \u00d7 1.15: the angle looks like 60\u00b0, or it was measured from the other face. Check the Angle is 30; if it is, write on the card that the app measured it from the other face."},{"volume":5960,"text":"Both sides of the cut look like 2: the angle may still be 45\u00b0. Set the Angle to 30."}]}},{"id":"P06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2098.5,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2672,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11623.01,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P07b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":11497.35,"bbox":[[0,0,0],[60,40,5]]}},{"id":"P08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13288.94,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":13006.19,"bbox":[[-30,-30,0],[30,30,5]]}},{"id":"P09a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6250,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P09b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6300,"bbox":[[-10,-20,0],[10,20,10]]}},{"id":"P10a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":825.71}},{"id":"P10b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1290.17}},{"id":"P11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,30]]}},{"id":"P11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[-10,-10,0],[10,10,40]]}},{"id":"P12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"size":[20,30,10]}},{"id":"P12b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9375,"size":[25,30,12.5]}},{"id":"P13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,15],[5,5,20]]}},{"id":"P13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,20],[5,5,25]]}},{"id":"P14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":299.43}},{"id":"P14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":318.09}},{"id":"P15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"P16a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"size":[5,5,20]}},{"id":"S01a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":12000,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S01b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2.5,"bend_radius":1,"k_factor":0.44},"volume":15000,"bbox":[[0,0,0],[100,60,2.5]]}},{"id":"S02a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]]}},{"id":"S02b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16428.32,"bbox":[[0,0,0],[100,null,25]]}},{"id":"S02c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"The volume depends on the option you picked; we compare it by hand."}},{"id":"S02f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[100,null,20]],"manual":"A part-width flange adds bend reliefs at its ends; we compare it by hand."}},{"id":"S02h","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"bbox":[[0,0,0],[100,null,20]],"manual":"The relief depth doesn't change this part's shape, so we check the setting in the file by hand."}},{"id":"S02i","scripted":false,"why_not":"Installed ordered Flange has no bend-transition choice: Flange/Flanges type-library inventory has no member or argument; COM BendTransition setter probe rejected the member (2026 CE)","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"We check the bend transition by hand."}},{"id":"S03a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S03f","scripted":false,"why_not":"Probed 2026 CE full-width/default round bend relief with the specified circular corner relief leaves this twin identical to S03a (volume, faces, bounds and vertex fingerprint); cannot satisfy differs_from while preserving the requested defaults","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"differs_from":"a","hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}]}},{"id":"S04a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8}},{"id":"S04b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":17027.88}},{"id":"S04c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A double hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A teardrop hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04e","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A rolled hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S04f","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":16970.8,"manual":"Folding the hem the other way keeps the same size and volume, so we check the direction in the file by hand."}},{"id":"S04g","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"manual":"A longer hem has values the recipe leaves as they come; we check it by hand.","differs_from":"a"}},{"id":"S05a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"bbox":[[0,0,0],[null,null,20]],"hints":[{"bbox":[[null,null,null],[null,null,25]],"text":"The flanges are 25 tall; the recipe says 20. Also check the bend radius is 1: a new rule can default it to the thickness (2)."}],"flat":[116.95,76.95]}},{"id":"S06a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32}},{"id":"S06c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief width doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S06d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":15428.32,"manual":"The relief shape doesn't change this part's size or volume, so we check the setting in the file by hand."}},{"id":"S07a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11996.14,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11989.27,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S07c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11984.55,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13a","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11943.45,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13b","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11830.35,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13c","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]]}},{"id":"S13d","scripted":true,"why_not":"","progid":"SolidEdge.SheetMetalDocument","suffix":".psm","expect":{"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44},"volume":11660.71,"bbox":[[0,0,0],[100,60,2]],"flat":[100,60]}},{"id":"A01a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01c","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01d","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A01e","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A02b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A03b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A04b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A05b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A06b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A07b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A08b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A09b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10a","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"A10b","scripted":true,"why_not":"","progid":"SolidEdge.AssemblyDocument","suffix":".asm","expect":{}},{"id":"X01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2000,"bbox":[[0,0,0],[50,10,5]]}},{"id":"X01c","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1000,"bbox":[[30,0,0],[50,10,5]]}},{"id":"X02a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5607.3,"bbox":[[-20,-15,0],[20,15,5]],"hints":[{"volume":6000,"text":"The block is solid: the extrude took the disc too. Take only the region between the circle and the rectangle."}]}},{"id":"X02b","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":392.7,"bbox":[[-5,-5,0],[5,5,5]]}},{"id":"X02c","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-20,-15,0],[20,15,5]]}},{"id":"X03a","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":500,"bbox":[[20,10,0],[30,20,5]]}},{"id":"X03b","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3000,"bbox":[[0,0,0],[30,20,5]]}},{"id":"X03c","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5500,"bbox":[[0,0,0],[50,30,5]]}},{"id":"X04a","scripted":false,"why_not":"The profile has to be closed by a projected (associative) edge of the model; Solid Edge would need an included edge in the sketch, and drawing a line over the edge instead is a different sketch","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6500,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"X04b","scripted":false,"why_not":"The profile has to be closed by a projected (associative) edge of the model; Solid Edge would need an included edge in the sketch, and drawing a line over the edge instead is a different sketch","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5700,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X05a","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[0,0,0],[50,20,10]]}},{"id":"X05b","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8000,"bbox":[[0,0,0],[50,20,15]]}},{"id":"X06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":785.4,"bbox":[[-10,0,0],[10,10,5]]}},{"id":"X06c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":1392.7,"bbox":[[-15,-5,0],[15,5,5]]}},{"id":"X07a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X07b","scripted":false,"why_not":"Solid Edge extrudes every closed region of the profile it is given and has no call to pick some regions of one sketch, so this region selection cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5980.69,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X08b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5946.35,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"X09a","scripted":false,"why_not":"A closed, smooth interpolation spline through points has no confirmed Solid Edge call; a spline closed by repeating its first point makes a corner at the join, so the shape would differ","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"bbox":[[null,null,0],[null,null,5]]}},{"id":"X10a","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10b","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10c","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10d","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10e","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10f","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X10g","scripted":false,"why_not":"Solid Edge has no Coil feature with pitch/revolution/height sizing, taper and spiral types from one circle; its helical tools take different inputs, so this feature cannot be reproduced exactly","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X11b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12b","scripted":false,"why_not":"Solid Edge takes a pattern direction from the reference plane axes and has no confirmed way to flip one direction on its own","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X12c","scripted":false,"why_not":"Solid Edge takes a pattern direction from the reference plane axes and has no confirmed way to flip one direction on its own","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X13b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X14b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"X15b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"E01a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E01b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":6000,"bbox":[[-10,-15,-5],[10,15,5]]}},{"id":"E01c","scripted":false,"why_not":"The finite extrusion call takes one distance and a side or a symmetric pair; two independent distances (10 up, 4 down) are not exposed","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":8400,"bbox":[[-10,-15,-4],[10,15,10]]}},{"id":"E01d","scripted":false,"why_not":"The first feature of a part has to be a finite extrusion; between-plane and to-plane extents exist only for later features, so this base feature cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7200,"bbox":[[-10,-15,0],[10,15,12]]}},{"id":"E01e","scripted":false,"why_not":"The first feature of a part has to be a finite extrusion; between-plane and to-plane extents exist only for later features, so this base feature cannot be made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9000,"bbox":[[-10,-15,-3],[10,15,12]]}},{"id":"E01f","scripted":false,"why_not":"The finite extrusion call has no draft angle, so the tapered extent cannot be set","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":5572.76,"bbox":[[-10,-15,0],[10,15,10]],"hints":[{"volume":6447.65,"text":"The taper went outward, so the block widens as it rises. Use \u22125\u00b0 (or flip the taper) so it narrows."}]}},{"id":"E02a","scripted":false,"why_not":"An ordered Solid Edge part joins an overlapping protrusion into its one body, so a second separate solid body is not made","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9015.93,"bbox":[[-10,-15,0],[10,15,15]],"hints":[{"volume":7005.31,"text":"The cylinder joined the block. For a, the operation is New Solid, so it stays a second body."}]}},{"id":"E02b","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":7005.31,"bbox":[[-10,-15,0],[10,15,15]]}},{"id":"E02c","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E02d","scripted":false,"why_not":"Solid Edge has no Intersect operation for an extruded protrusion that keeps only the overlap with the existing body","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":2010.62,"bbox":[[-8,-8,0],[8,8,10]]}},{"id":"E02e","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":3989.38,"bbox":[[-10,-15,0],[10,15,10]]}},{"id":"E03a","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"Only the x 0\u202630 side is left. For a, the method is Split Solid, so both bodies stay."},{"volume":42000,"text":"Only the x 30\u2026100 side is left. For a, the method is Split Solid, so both bodies stay."}]}},{"id":"E03b","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":18000,"bbox":[[0,0,0],[30,60,10]],"hints":[{"volume":42000,"text":"The wrong side was removed: b keeps x 0\u202630 and removes the +X side."}]}},{"id":"E03c","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":42000,"bbox":[[30,0,0],[100,60,10]],"hints":[{"volume":18000,"text":"The wrong side was removed: c keeps x 30\u2026100 and removes the \u2212X side."}]}},{"id":"E03d","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"bbox":[[0,0,0],[100,60,10]],"manual":"Splitting with a surface gives the same bodies as the work plane, so we check the method in the file by hand."}},{"id":"E03e","scripted":false,"why_not":"Solid Edge has no confirmed scripting call that splits one ordered solid into two bodies, trims it, or splits its face with a plane or surface tool","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":60000,"differs_from":"a"}},{"id":"D01a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01c","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01d","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01e","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01f","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01g","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D01h","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D02a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D03a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D03b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D03c","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D04a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":9608.63,"bbox":[[0,0,0],[40,30,30]]}},{"id":"D05a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D06a","scripted":true,"why_not":"","progid":"SolidEdge.PartDocument","suffix":".par","expect":{"volume":21214.6,"bbox":[[0,0,0],[60,40,10]]}},{"id":"D07a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D08a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D08b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D09a","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}},{"id":"D09b","scripted":false,"why_not":"Drawings (Solid Edge Draft documents) are not built yet: the sheet, view and saved-drawing calls have not been checked against an installed Solid Edge, and the Fusion-only drawings also need model recipes (F01a, F04a, F10a) that this program does not have","progid":"SolidEdge.PartDocument","suffix":".par","expect":{}}]
'@
[SolidEdgeFixtureBuilder]::Run($OutputFolder, $designs)
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = [SolidEdgeFixtureBuilder]::RunFolder
[IO.Compression.ZipFile]::CreateFromDirectory($run, ($run + '.zip'), [IO.Compression.CompressionLevel]::Optimal, $true)
Write-Output ('Output folder: ' + $run)
Write-Output ($run + '.zip')
