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
    Public Const BuilderVersion As String = "2026.11.22.3"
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
    Private Function EdgeStartsLow(ByVal edge As Object) As Boolean
391: Dim start(2), finish(2) As Double
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
394: Dim axis As Integer = 0
        For k As Integer = 1 To 2
396: If Math.Abs(finish(k) - start(k)) > Math.Abs(finish(axis) - start(axis)) Then axis = k
        Next
398: Return start(axis) < finish(axis)
    End Function
    ' Real run on z87 (2026-11-22): the from-end flange extents count from the edge's own start vertex (type 138) or end
    ' vertex (139); the two-offset type (140) takes the start-vertex offset first. The recipes count from the low end.
    Private Function FlangeExtent(ByVal edge As Object, ByVal kind As String) As Integer
403: If kind = "offset" Then Return CInt(ApiConstant("FeaturePropertyConstants", "igFlangeFromBothEndsOfEdge"))
404: Return CInt(ApiConstant("FeaturePropertyConstants", If(EdgeStartsLow(edge), "igFlangeStartFromEndEdge", "igFlangeEndFromEndEdge")))
    End Function
    Private Function FlangeWidth1(ByVal edge As Object, ByVal kind As String, ByVal first As Double, ByVal second As Double) As Double
407: If kind = "offset" AndAlso Not EdgeStartsLow(edge) Then Return second
408: Return first
    End Function
    Private Function FlangeWidth2(ByVal edge As Object, ByVal kind As String, ByVal first As Double, ByVal second As Double) As Double
411: If kind = "offset" AndAlso Not EdgeStartsLow(edge) Then Return first
412: Return second
    End Function
    Private Function InvokeFlange(ByVal flanges As Object, ByVal values As Object()) As Object
415: Dim method As System.Reflection.MethodInfo = ApiType("Flanges").GetMethod("Add")
416: Return method.Invoke(flanges, BindFlangeArguments(method, values))
    End Function
    Public Sub DiagnoseFlange(ByVal output As String)
        Directory.CreateDirectory(output)
        RunFolder = output
421: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
        InitializeInterop(app)
423: Dim alerts As Boolean = CBool(app.DisplayAlerts)
424: Dim methods As New List(Of System.Reflection.MethodInfo)()
        Try
            app.DisplayAlerts = False
            LogMessage("BEGIN flange diagnostic; volumes m^3; endpoints and ranges m; fresh document per attempt")
            ' Inventory first, including all creation members on Flanges and any flange member on Models.
            For Each owner As String In New String() {"Flanges", "Models", "EdgebarFeatures"}
                Try
431: Dim found As Integer = 0
                    For Each method As System.Reflection.MethodInfo In ApiType(owner).GetMethods()
433: If method.Name.IndexOf("Flange", StringComparison.OrdinalIgnoreCase) < 0 AndAlso Not (owner = "Flanges" AndAlso method.Name.StartsWith("Add")) Then Continue For
                        found += 1
435: Dim parameters As New List(Of String)()
                        For Each p As System.Reflection.ParameterInfo In method.GetParameters()
                            parameters.Add(p.Name & ":" & p.ParameterType.ToString() & If(p.IsOptional, " optional", " required"))
                        Next
                        LogMessage("INSTALLED " & owner & "." & method.Name & "(" & String.Join(", ", parameters.ToArray()) & ") -> " & method.ReturnType.ToString())
440: If method.Name.StartsWith("Add") Then methods.Add(method)
                    Next
                    LogMessage(owner & " matching methods=" & CStr(found))
                Catch ex As Exception
                    LogMessage(owner & " inventory unavailable: " & SafeError(ex))
                End Try
            Next
            ' Eight straight perimeter edges: four at z=.002 and four at z=0.
448: Dim corners As Double(,) = {{0, 0}, {0.1, 0}, {0.1, 0.06}, {0, 0.06}}
449: Dim attempt As Integer = 0
            For Each method As System.Reflection.MethodInfo In methods
            For Each z As Double In New Double() {0.002, 0.0}
            For edgeIndex As Integer = 0 To 3
            For Each side As String In New String() {"igLeft", "igRight"}
            For Each thickness As String In New String() {"igLeft", "igRight", "missing"}
            For Each recompute As Boolean In New Boolean() {False, True}
                attempt += 1
457: Dim doc As Object = Nothing, model As Object = Nothing, flange As Object = Nothing
458: Dim label As String = "case=" & CStr(attempt) & " " & method.DeclaringType.Name & "." & method.Name & " edge=" & CStr(edgeIndex) & " z=" & CStr(z) & " side=" & side & " thickness=" & thickness & " recompute=" & CStr(recompute)
                LogMessage(label)
                Try
                    model = DiagnosticBaseTab(app, doc)
                    DiagnosticReadings(doc, model, Nothing, "before")
463: Dim j As Integer = (edgeIndex + 1) Mod 4
464: Dim x As Double = (corners(edgeIndex, 0) + corners(j, 0)) / 2
465: Dim y As Double = (corners(edgeIndex, 1) + corners(j, 1)) / 2
466: Dim edge As Object = EdgeAt(model, x, y, z, If(edgeIndex Mod 2 = 0, 0, 1))
467: Dim a(2), b(2) As Double
                    edge.StartVertex.GetPointData(a)
                    edge.EndVertex.GetPointData(b)
                    LogMessage("selected endpoints(m)=" & String.Join(",", Array.ConvertAll(a, Function(v) CStr(v))) & " -> " & String.Join(",", Array.ConvertAll(b, Function(v) CStr(v))))
471: Dim face As Object = FaceAt(model, x, y, z, 0, 0, If(z > 0, 1, -1))
472: Dim matchPlane As Object = Nothing
473: If method.Name = "AddByMatchFace" Then
474: Dim axis As Integer = If(edgeIndex Mod 2 = 0, 1, 0)
475: Dim base As Object = BasePlane(doc, If(axis = 1, "XZ", "YZ"))
476: Dim location As Double = If(axis = 1, y, x)
477: Dim sign As Integer = If(edgeIndex = 0 OrElse edgeIndex = 3, -1, 1)
478: Dim offset As Double = location + sign * 0.02
                        matchPlane = doc.RefPlanes.AddParallelByDistance(base, Math.Abs(offset), PlaneSide(base, axis, If(offset >= 0, 2, 1)))
                        LogMessage("MatchFace reference plane offset(m)=" & CStr(offset))
                    End If
482: Dim owner As Object = Nothing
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
494: Dim args As Object() = DiagnosticArguments(method, edge, face, matchPlane, side, thickness)
                    Try
                        flange = method.Invoke(owner, args)
                        LogMessage("creation returned " & If(flange Is Nothing, "Nothing", "object"))
                    Catch ex As Exception
                        LogMessage("creation failed: " & SafeError(ex))
                    End Try
501: If recompute Then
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
513: If doc IsNot Nothing Then
                        Try
515: doc.Close(False, System.Reflection.Missing.Value, False)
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
535: Dim normal(2), root(2) As Double
536: Dim plane As Object = planes.GetValue(i)
537: plane.GetNormal(normal)
538: plane.GetRootPoint(root)
            LogMessage("Loft section " & CStr(i) & " root(m)=" & String.Join(",", Array.ConvertAll(root, Function(v) CStr(v))) & " normal=" & String.Join(",", Array.ConvertAll(normal, Function(v) CStr(v))))
            For j As Integer = 0 To i - 1
541: Dim otherNormal(2), otherRoot(2) As Double
542: Dim other As Object = planes.GetValue(j)
                other.GetNormal(otherNormal)
                other.GetRootPoint(otherRoot)
545: Dim dot As Double = 0, distance As Double = 0
                For k As Integer = 0 To 2
                    dot += normal(k) * otherNormal(k)
                    distance += normal(k) * (root(k) - otherRoot(k))
                Next
550: If Math.Abs(dot) > 0.999999 AndAlso Math.Abs(distance) < 0.0000001 Then Throw New Exception("Coincident loft section planes")
            Next
        Next
    End Sub

    Private Function BodyVolume(ByVal doc As Object) As Double
556: Dim total As Double = 0
        For i As Integer = 1 To doc.Models.Count
558: Dim volume As Double = CDbl(doc.Models.Item(i).Body.Volume)
559: If Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid body volume")
            total += volume
        Next
562: Return total
    End Function
    Private Sub CheckFeature(ByVal doc As Object, ByVal feature As Object, ByVal before As Double, ByVal effect As String, ByVal label As String, ByVal isModel As Boolean)
        ' Real Solid Edge 2026: reading Status (or a Model's Features) on a good feature can raise E_FAIL, and
        ' Status codes vary by feature type. The volume change is the dependable signal: a feature that leaves
        ' the body unchanged (or an additive one that does not add) is a silent failure.
568: If feature Is Nothing Then Throw New Exception(label & ": returned no feature")
569: Dim after As Double = BodyVolume(doc)
570: Dim tolerance As Double = Math.Max(0.000000000000001, Math.Abs(before) * 0.000000001)
571: If Math.Abs(after - before) <= tolerance OrElse (effect = "add" AndAlso after <= before + tolerance) Then Throw New Exception(label & ": feature changed nothing or did not add material; volume before=" & CStr(before) & " after=" & CStr(after) & " m^3")
572: If label = "model.MultiEdgeFlanges.Add" OrElse label = "model.Flanges.Add" Then
573: Dim low(2), high(2) As Double
            doc.Models.Item(1).Body.GetRange(low, high)
575: If (flangeDirection = "+Z" AndAlso high(2) <= flangeBeforeHigh(2) + 0.0000001) OrElse (flangeDirection = "-Z" AndAlso low(2) >= flangeBeforeLow(2) - 0.0000001) Then Throw New Exception(label & ": flange did not grow in requested direction " & flangeDirection)
        End If
    End Sub
    Private flangeBeforeLow(2), flangeBeforeHigh(2) As Double
    Private flangeDirection As String
    Private Function FlangeDiagnostic(ByVal model As Object, ByVal direction As String, ByVal edge As Object, ByVal side As Object, ByVal height As Double, ByVal radius As Double, ByVal neutral As Double, ByVal angle As Double) As Object
581: Dim start(2), finish(2) As Double
        flangeDirection = direction
        model.Body.GetRange(flangeBeforeLow, flangeBeforeHigh)
        edge.StartVertex.GetPointData(start)
        edge.EndVertex.GetPointData(finish)
        flangeDiagnosticText = "MultiEdgeFlanges.Add endpoints(m)=(" & String.Join(",", Array.ConvertAll(Of Double, String)(start, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ") -> (" & String.Join(",", Array.ConvertAll(Of Double, String)(finish, Function(v As Double) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & "); side=" & CStr(side) & ", length(m)=" & CStr(height) & ", radius and neutral factor taken from the document rules (" & CStr(radius) & ", " & CStr(neutral) & "), angle(rad)=" & CStr(angle) & ", one edge"
587: Dim method As System.Reflection.MethodInfo = ApiType("MultiEdgeFlanges").GetMethod("Add")
588: If method Is Nothing Then Throw New Exception("Installed MultiEdgeFlanges.Add signature missing")
589: If method.GetParameters().Length <> 26 Then Throw New Exception("Installed MultiEdgeFlanges.Add has " & CStr(method.GetParameters().Length) & " parameters; expected 26")
590: If height <= 0 Then Throw New Exception("FlangeLength must be positive metres")
591: Return Nothing
    End Function
    Private Function PlaneSide(ByVal plane As Object, ByVal axis As Integer, ByVal side As Integer) As Integer
        Try
595: If side = 3 Then Return side
596: Dim normal(2) As Double
597: plane.GetNormal(normal)
598: If Math.Abs(normal(axis)) < 0.999999 Then Throw New Exception("Extrusion/offset axis is not normal to sketch plane")
599: Return If(normal(axis) < 0, 3-side, side)
        Catch ex As Exception
601: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Coordinate(ByVal profile As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal index As Integer) As Double
        Try
607: Dim u, v As Double
608: profile.Convert3DCoordinate(x, y, z, u, v)
609: Return If(index = 0, u, v)
        Catch ex As Exception
611: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function BasePlane(ByVal doc As Object, ByVal name As String) As Object
        Try
        ' Identify defaults by measured normals, independent of template plane order.
618: Dim axis As Integer = If(name = "XY", 2, If(name = "XZ", 1, 0))
619: Dim matches As New List(Of Object)()
        For i As Integer = 1 To doc.RefPlanes.Count
621: Dim candidate As Object = doc.RefPlanes.Item(i)
622: Dim normal(2), root(2) As Double
623: candidate.GetNormal(normal)
624: candidate.GetRootPoint(root)
625: If Math.Abs(normal(axis)) > 0.999999 AndAlso Math.Abs(root(axis)) < 0.0000001 Then matches.Add(candidate)
        Next
627: If matches.Count <> 1 Then Throw New Exception("Expected one origin reference plane " & name & "; found " & matches.Count)
628: Return matches(0)
        Catch ex As Exception
630: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function Unique(ByVal matches As List(Of Object), ByVal label As String) As Object
        Try
636: If matches.Count <> 1 Then Throw New Exception(label & " selector expected one match; found " & matches.Count)
637: Return matches(0)
        Catch ex As Exception
639: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
        Try
645: Dim matches As New List(Of Object)()
646: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
648: Dim face As Object = faces.Item(i)
649: Dim low(2), high(2) As Double
650: Dim points() As Double = {x, y, z}
651: face.GetRange(low, high)
652: Dim inside As Boolean = True
            For k As Integer = 0 To 2
654: If points(k) < low(k) - 0.0000001 OrElse points(k) > high(k) + 0.0000001 Then inside = False
            Next
656: If inside Then
657: Dim guess(1), deviations(0), parameters(1), normal(2), evaluated(2) As Double
                deviations(0) = 0.0000001
659: Dim flags(0) As Integer
660: Dim onFace(0) As Boolean
661: face.GetParamAtPoint(1, points, guess, deviations, parameters, flags)
662: face.GetNormal(1, parameters, normal)
663: face.GetPointAtParam(1, parameters, evaluated)
664: face.GetParamOnFace(1, parameters, onFace)
665: Dim distance As Double = Math.Sqrt((evaluated(0)-x)^2 + (evaluated(1)-y)^2 + (evaluated(2)-z)^2)
666: If onFace(0) AndAlso flags(0) = 0 AndAlso distance < 0.0000001 AndAlso normal(0) * nx + normal(1) * ny + normal(2) * nz > 0.999999 Then matches.Add(face)
            End If
        Next
669: Return Unique(matches, "face")
        Catch ex As Exception
671: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function EdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal axis As Integer) As Object
        Try
677: Dim matches As New List(Of Object)()
678: Dim edges As Object = model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To edges.Count
680: Dim edge As Object = edges.Item(i)
681: Dim low(2), high(2) As Double
682: Dim point() As Double = {x, y, z}
683: edge.GetRange(low, high)
684: Dim fits As Boolean = high(axis) - low(axis) > 0.0000001
            For k As Integer = 0 To 2
686: If point(k) < low(k) - 0.0000001 OrElse point(k) > high(k) + 0.0000001 Then fits = False
687: If k <> axis AndAlso high(k) - low(k) > 0.0000001 Then fits = False
            Next
689: If fits Then matches.Add(edge)
        Next
691: Return Unique(matches, "straight edge")
        Catch ex As Exception
693: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function VertexAt(ByVal edge As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
        Try
699: Dim matches As New List(Of Object)()
        For Each vertex As Object In New Object() {edge.StartVertex, edge.EndVertex}
701: Dim p(2) As Double
702: vertex.GetPointData(p)
703: If Math.Abs(p(0)-x) + Math.Abs(p(1)-y) + Math.Abs(p(2)-z) < 0.0000001 Then matches.Add(vertex)
        Next
705: Return Unique(matches, "vertex")
        Catch ex As Exception
707: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function AdjacentFaces(ByVal model As Object, ByVal edge As Object) As List(Of Object)
712: Dim matches As New List(Of Object)()
713: Dim faces As Object = model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll"))
        For i As Integer = 1 To faces.Count
715: Dim face As Object = faces.Item(i)
716: Dim edges As Object = face.Edges
            For j As Integer = 1 To edges.Count
718: If CStr(edges.Item(j).ID) = CStr(edge.ID) Then
                    matches.Add(face)
                    Exit For
                End If
            Next
        Next
724: Return matches
    End Function

    Private Function ChamferFace(ByVal model As Object, ByVal edge As Object, ByVal flip As Boolean) As Object
        Try
        ' Canonical order by world-space bounds, rather than transient face indices.
730: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
731: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
732: Dim a As Object = faces.Item(0), b As Object = faces.Item(1)
733: Dim sa As String = FaceKey(a), sb As String = FaceKey(b)
734: If sa = sb Then Throw New Exception("Cannot order adjacent chamfer faces")
735: Return If((String.CompareOrdinal(sa, sb) < 0) Xor flip, a, b)
        Catch ex As Exception
737: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function FaceKey(ByVal face As Object) As String
        Try
743: Dim low(2), high(2) As Double
744: face.GetRange(low, high)
745: Return String.Join(",", Array.ConvertAll(low, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture))) & ";" & String.Join(",", Array.ConvertAll(high, Function(v) v.ToString("R", Globalization.CultureInfo.InvariantCulture)))
        Catch ex As Exception
747: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Function OtherFace(ByVal model As Object, ByVal edge As Object, ByVal face As Object) As Object
        Try
753: Dim faces As List(Of Object) = AdjacentFaces(model, edge)
754: If faces.Count <> 2 Then Throw New Exception("Chamfer edge must have two adjacent faces")
755: If CStr(faces.Item(0).ID) <> CStr(face.ID) AndAlso CStr(faces.Item(1).ID) <> CStr(face.ID) Then Throw New Exception("Reference face is not adjacent to chamfer edge")
        For i As Integer = 0 To 1
757: If CStr(faces.Item(i).ID) <> CStr(face.ID) Then Return faces.Item(i)
        Next
759: Throw New Exception("No opposite chamfer face")
        Catch ex As Exception
761: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function

    Private jointRecords As New List(Of Object)()
    Private Sub CheckJoint(ByVal relation As Object, ByVal kind As String, ByVal offset As Double, ByVal angle As Double, ByVal aligned As Boolean)
768: Dim status As Integer=CInt(relation.Status), detailed As Integer=CInt(relation.DetailedStatus)
769: Dim record As New Dictionary(Of String,Object) From {{"kind",kind},{"status",status},{"detailed_status",detailed}}
        jointRecords.Add(record)
771: Dim misses As New List(Of String)()
        CompareNumber(misses,"joint status",status,ApiConstant("Relation3dStatusConstants","igRelation3dStatusSolved"),0)
        CompareNumber(misses,"joint detailed status",detailed,ApiConstant("Relation3dDetailedStatusConstants","igRelation3dDetailedStatusSolved"),0)
774: Dim topology1 As Boolean=False,topology2 As Boolean=False
775: Dim element1 As Object=relation.GetElement1(topology1),element2 As Object=relation.GetElement2(topology2)
        record("references")=New Boolean(){element1 IsNot Nothing,element2 IsNot Nothing}
777: If element1 Is Nothing OrElse element2 Is Nothing OrElse relation.Occurrence1 Is Nothing OrElse relation.Occurrence2 Is Nothing Then misses.Add("joint must retain two occurrence geometry references")
778: If kind="planar" Then
            record("offset_mm")=CDbl(relation.Offset)*1000
            record("normals_aligned")=CBool(relation.NormalsAligned)
            CompareNumber(misses,"joint offset mm",record("offset_mm"),offset*1000,LengthTolerance)
782: If CBool(record("normals_aligned"))<>aligned Then misses.Add("joint normal alignment: measured " & CStr(record("normals_aligned")) & ", expected " & CStr(aligned))
        ElseIf kind="angular" Then
            record("angle_deg")=CDbl(relation.Angle)*180/Math.PI
            CompareNumber(misses,"joint angle deg",record("angle_deg"),angle*180/Math.PI,0.01)
        End If
787: If misses.Count>0 Then
788: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub
    Private Sub CheckAssembly(ByVal doc As Object, ByVal components As Integer, ByVal relations As Integer, ByVal joints As Integer)
794: Dim misses As New List(Of String)()
        CompareNumber(misses,"assembly components",doc.Occurrences.Count,components,0)
        CompareNumber(misses,"assembly relationships",doc.Relations3d.Count,relations,0)
        CompareNumber(misses,"assembly joints",jointRecords.Count,joints,0)
798: If misses.Count>0 Then
799: Dim ex As New Exception(String.Join("; ",misses.ToArray()))
            ex.Data("ExpectationMismatch")=True
            Throw ex
        End If
    End Sub

    Private Function CurvedEdgeAt(ByVal model As Object, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal tx As Double, ByVal ty As Double, ByVal tz As Double) As Object
806: Dim matches As New List(Of Object)()
807: Dim edges As Object=model.Body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(edges.Count)
809: Dim edge As Object=edges.Item(i)
810: If Not CBool(edge.IsClosed) Then Continue For
811: Dim points() As Double={x,y,z}, guess(0), deviations(0), parameters(0), evaluated(2), tangent(2) As Double
812: Dim flags(0) As Integer
            deviations(0)=0.0000001
814: edge.GetParamAtPoint(1,points,guess,deviations,parameters,flags)
815: edge.GetPointAtParam(1,parameters,evaluated)
816: edge.GetTangent(1,parameters,tangent)
817: Dim distance As Double=Math.Sqrt((evaluated(0)-x)^2+(evaluated(1)-y)^2+(evaluated(2)-z)^2)
818: Dim norm As Double=Math.Sqrt(tangent(0)^2+tangent(1)^2+tangent(2)^2)*Math.Sqrt(tx^2+ty^2+tz^2)
819: If flags(0)=0 AndAlso distance<0.0000001 AndAlso norm>0 AndAlso Math.Abs(tangent(0)*tx+tangent(1)*ty+tangent(2)*tz)/norm>0.999999 Then matches.Add(edge)
        Next
821: Return Unique(matches,"closed curved edge")
    End Function
    Private Sub SuppressOccurrence(ByVal occurrence As Object, ByVal suppress As Boolean)
824: Dim variable As Object=If(CBool(occurrence.HasSuppressionVariable()),occurrence.GetSuppressionVariable(),occurrence.AddSuppressionVariable())
        variable.Suppress=suppress
826: If CBool(variable.Suppress)<>suppress Then Throw New Exception("Occurrence suppression did not persist")
    End Sub
    Private Sub AssemblyState(ByVal doc As Object, ByVal occurrences As Array, ByVal name As String, ByVal active As String, ByVal modelState As Boolean)
829: BlankProperties(doc)
        doc.Save()
831: If modelState Then
            stepName="CreateFamilyFile"
            doc.CreateFamilyFile("master",name,False)
834: Dim members As Object=doc.AssemblyFamilyMembers
            stepName="Family.ActivateMember/second"
            members.ActivateMember(name)
            For Each occurrence As Object In occurrences
                stepName="Family.ExcludeObject"
                members.Item(name).ExcludeObject(occurrence)
            Next
            stepName="Family.ActivateMember/final"
            members.ActivateMember(active)
843: If CStr(members.ActiveMember)<>active Then Throw New Exception("Assembly member activation did not persist")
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
857: If CBool(occurrence.Visible)<>(active="Default") Then Throw New Exception("View representation visibility did not persist")
            Next
        End If
    End Sub

    Private Function MultiFlange(ByVal doc As Object, ByVal model As Object, ByVal payload As String, ByVal thickness As Double, ByVal radius As Double, ByVal neutral As Double) As Object
863: Dim serializer As New JavaScriptSerializer(),settings As Object=serializer.DeserializeObject(payload)
864: Dim originalLow(2),originalHigh(2) As Double:model.Body.GetExactRange(originalLow,originalHigh)
865: If settings.ContainsKey("bend_radius") Then radius=CDbl(settings("bend_radius"))/1000
        For Each selector As Object In settings("edges")
            stepName="multi-edge MultiEdgeFlanges.Add"
868: Dim geometry As Object=selector("edge"),point As Object=geometry("through")
869: Dim edge As Object=EdgeAt(model,CDbl(point(0))/1000,CDbl(point(1))/1000,CDbl(point(2))/1000,"XYZ".IndexOf(CStr(geometry("dir"))))
870: Dim before As Double=BodyVolume(doc),m As Object=System.Reflection.Missing.Value
871: Dim feature As Object=InvokeMultiEdgeFlange(model.MultiEdgeFlanges,New Object(){1,New Object(){edge},If(CStr(settings("direction"))="+Z",2,1),CDbl(settings("height"))/1000,m,m,ApiConstant("FeaturePropertyConstants","igOutsideDimension"),m,m,m,m,m,m,m,m,CDbl(settings("angle"))*Math.PI/180,134,m,m,m,m,m,m,m,m,m})
            CheckFeature(doc,feature,before,"add","multi flange edge",False)
873: Dim grownLow(2),grownHigh(2) As Double:model.Body.GetExactRange(grownLow,grownHigh)
874: Dim z1 As Double=grownLow(2),z2 As Double=grownHigh(2)
875: If CStr(settings("direction"))="+Z" AndAlso (z2<=originalHigh(2)+0.0000001 OrElse z1<originalLow(2)-0.0000001) Then Throw New Exception("Multi-edge flange direction differs from +Z")
876: Dim relief As String=If(settings.ContainsKey("bend_relief"),CStr(settings("bend_relief")),"default")
877: Dim width As Double=-1
878: If settings.ContainsKey("bend_relief_width") AndAlso Not TypeOf settings("bend_relief_width") Is String Then width=CDbl(settings("bend_relief_width"))/1000
879: If relief<>"default" OrElse width>=0 Then FlangeRelief(feature,relief,width,-1)
        Next
        stepName="CloseCorners.Add/base thickness edge"
882: Dim input As Object=EdgeAt(model,originalHigh(0)-radius-thickness,originalHigh(1)-radius-thickness,(originalLow(2)+originalHigh(2))/2,2)
883: Dim treatment As Integer
        Select Case CStr(settings("corner_relief"))
        Case "round":treatment=5
        Case "square":treatment=8
        Case "tear":treatment=4
        Case Else:Throw New Exception("Unknown corner relief shape")
        End Select
890: Dim size As Double=CDbl(settings("corner_relief_size"))/1000,gap As Double=CDbl(settings("corner_gap"))/1000
891: Dim previous As Double=BodyVolume(doc)
892: Dim corner As Object=ApiType("CloseCorners").GetMethod("Add").Invoke(model.CloseCorners,New Object(){input,1,treatment,size,gap,0.5,0.0,size,Math.PI/4})
893: If CInt(corner.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Corner relief Status=" & corner.Status)
        CheckFeature(doc,corner,previous,"change","corner relief",False)
895: If CInt(corner.TreatmentType)<>treatment OrElse Math.Abs(CDbl(corner.CornerGap)-gap)>0.000000001 Then Throw New Exception("Corner relief type/gap differs from recipe")
896: If treatment=5 AndAlso Math.Abs(CDbl(corner.TreatmentDiameter)-size)>0.000000001 Then Throw New Exception("Corner relief diameter differs from recipe")
897: If treatment=8 AndAlso Math.Abs(CDbl(corner.SquareSize)-size)>0.000000001 Then Throw New Exception("Square corner relief size differs from recipe")
898: Return corner
    End Function

    Private Function MakeHem(ByVal doc As Object, ByVal model As Object, ByVal kind As String, ByVal direction As String, ByVal gap As Double, ByVal length As Double, ByVal thickness As Double, ByVal neutral As Double) As Object
        stepName="Hems.Add"
903: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
904: Dim y As Double=If(direction="-Y",high(1)-thickness,high(1))
905: Dim edge As Object=EdgeAt(model,(low(0)+high(0))/2,y,high(2),0)
906: Dim radius As Double,straight As Double,hemType As Integer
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
918: Throw New Exception("Unknown hem type " & kind)
        End Select
920: If radius<=0 OrElse straight<=0 Then Throw New Exception("Invalid hem radius or straight length")
921: Dim method As System.Reflection.MethodInfo=ApiType("Hems").GetMethod("Add")
922: Dim args As Object()={edge,hemType,radius,straight,9,11,14,thickness/2,4*thickness,1.5*Math.PI,0.0,thickness,thickness,neutral}
923: Dim feature As Object=method.Invoke(model.Hems,BindFlangeArguments(method,args))
924: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Hem feature Status=" & feature.Status & "; type=" & hemType & ", radius=" & radius & ", straight=" & straight)
925: Dim afterLow(2),afterHigh(2) As Double:model.Body.GetExactRange(afterLow,afterHigh)
926: If direction="-Y" AndAlso afterHigh(1)>high(1)+0.0000001 Then Throw New Exception("Hem grew in +Y; expected -Y")
927: If direction="+Y" AndAlso afterHigh(1)<=high(1)+0.0000001 Then Throw New Exception("Hem did not grow in +Y")
928: Return feature
    End Function

    Private Function UpperFlangeBounds(ByVal model As Object) As Double()
932: Dim bodyLow(2),bodyHigh(2) As Double
        model.Body.GetExactRange(bodyLow,bodyHigh)
934: Dim matches As New List(Of Double())(),faces As Object=model.Body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants","igQueryAll"))
        For i As Integer=1 To CInt(faces.Count)
936: Dim low(2),high(2) As Double
            faces.Item(i).GetRange(low,high)
938: If Math.Abs(low(1)-bodyHigh(1))<0.0000001 AndAlso Math.Abs(high(1)-bodyHigh(1))<0.0000001 AndAlso high(2)>0.01 AndAlso high(0)-low(0)>0.0000001 Then matches.Add(New Double(){low(0),high(0)})
        Next
940: If matches.Count<>1 Then Throw New Exception("Partial flange outer face expected one match; measured " & matches.Count)
941: Return matches(0)
    End Function
    Private Sub PartialFlange(ByVal doc As Object, ByVal model As Object, ByVal firstOffset As Double, ByVal width As Double, ByVal secondOffset As Double)
        stepName="partial flange extent"
        ' The extent was set in the MultiEdgeFlanges.Add call (this edge type has no editable width variables); read it
        ' back from the faces of the body: the flange's outer face must span the requested x range.
947: Dim low(2),high(2) As Double:model.Body.GetExactRange(low,high)
948: Dim span As Double=high(0)-low(0)
949: Dim wantedHigh As Double=If(width>=0,firstOffset+width,span-secondOffset)
950: Dim actual() As Double=UpperFlangeBounds(model)
951: If Math.Abs(actual(0)-(low(0)+firstOffset))>0.0000001 OrElse Math.Abs(actual(1)-(low(0)+wantedHigh))>0.0000001 Then Throw New Exception("Partial flange X bounds: measured " & actual(0)*1000 & "," & actual(1)*1000 & "; expected " & (low(0)+firstOffset)*1000 & "," & (low(0)+wantedHigh)*1000 & " mm")
        ' CheckFeature already gated the Status and the volume. Installed 2026 CE sometimes raises E_FAIL when a feature's
        ' Status is read right after the add, so this second read is best effort: the face bounds above are the gate.
954: Dim healthy As Integer = -1
        For attempt As Integer = 1 To 3
            Try
                healthy = CInt(model.MultiEdgeFlanges.Item(model.MultiEdgeFlanges.Count).Status)
                Exit For
            Catch ex As Exception
                LogMessage("Partial flange Status unreadable (attempt " & CStr(attempt) & "): " & SafeError(ex))
                System.Threading.Thread.Sleep(300)
            End Try
        Next
964: If healthy <> -1 AndAlso healthy <> CInt(ApiConstant("FeatureStatusConstants","igFeatureOK")) Then Throw New Exception("Partial flange edit left an unhealthy feature")
    End Sub
    Private Sub MakeFlatPattern(ByVal doc As Object, ByVal model As Object)
        stepName="FlatPatternModels.Add"
968: Dim flat As Object=doc.FlatPatternModels.Add(model)
969: Dim edge As Object=EdgeAt(model,0.05,0,0,0)
970: Dim face As Object=FaceAt(model,0.05,0.03,0.002,0,0,1)
971: Dim method As System.Reflection.MethodInfo=ApiType("FlatPatterns").GetMethod("Add")
        stepName="FlatPatterns.Add"
973: Dim feature As Object=method.Invoke(flat.FlatPatterns,New Object(){edge,face,edge.StartVertex,0})
974: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flat pattern feature Status=" & feature.Status)
975: Dim low(2),high(2) As Double
        flat.Body.GetExactRange(low,high)
977: If (high(0)-low(0))*(high(1)-low(1))*(high(2)-low(2))<=0 Then Throw New Exception("Flat pattern has no solid bounds")
        model.MakeActive()
979: If Not CBool(model.IsModelActive) Then Throw New Exception("Folded model did not reactivate")
    End Sub

    Private Function ParametricPlate(ByVal doc As Object, ByVal name As String, ByVal width As Double, ByVal height As Double, ByVal distance As Double, ByVal expression As String) As Object
        stepName="Variables.Add/plate_w"
984: Dim variable As Object=doc.Variables.Add(name,width.ToString("R",Globalization.CultureInfo.InvariantCulture) & " mm",1)
985: Dim profile As Object=doc.ProfileSets.Add().Profiles.Add(BasePlane(doc,"XY"))
986: Dim points As Double(,)={{-width/2000,-height/2000},{width/2000,-height/2000},{width/2000,height/2000},{-width/2000,height/2000}}
987: Dim lines(3) As Object
        For i As Integer=0 To 3
989: Dim j As Integer=(i+1) Mod 4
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
1001: Dim dimension As Object=profile.Dimensions.AddLength(lines(0))
        dimension.Value=width/1000
        dimension.Formula=name
1004: If CInt(profile.End(1))<>0 Then Throw New Exception("Parametric rectangle invalid")
1005: Dim profiles As Array=TypedArray("Profile",New Object(){profile})
1006: Dim model As Object=doc.Models.AddFiniteExtrudedProtrusion(1,profiles,PlaneSide(profile.Plane,2,2),distance/1000)
        stepName="depth variable query"
1008: Dim variables As Object=doc.Variables.Query("*")
1009: Dim bound As Integer=0
        For i As Integer=1 To CInt(variables.Count)
1011: Dim candidate As Object=variables.Item(i)
            Try
1013: Dim variableName As String=CStr(doc.Variables.GetName(candidate))
1014: If variableName<>name AndAlso Math.Abs(CDbl(candidate.Value)-distance/1000)<0.000000001 Then
1015: candidate.Formula=expression
1016: If CStr(candidate.Formula).Replace(" ","").ToLowerInvariant()<>expression.Replace(" ","").ToLowerInvariant() Then Throw New Exception("Depth formula did not persist")
                    bound+=1
                End If
            Catch ex As System.MissingMemberException
                ' Query can include non-numeric table rows; those cannot be depth dimensions.
            End Try
        Next
1023: If bound<>1 Then Throw New Exception("Depth expression expected one dimension; bound " & bound)
1024: If Math.Abs(CDbl(variable.Value)-width/1000)>0.000000001 OrElse CStr(dimension.Formula).ToLowerInvariant()<>name.ToLowerInvariant() Then Throw New Exception("Native width parameter binding differs from recipe")
1025: Return model
    End Function

    Private Sub FlangeRelief(ByVal feature As Object, ByVal relief As String, ByVal width As Double, ByVal depth As Double)
1029: If relief<>"default" Then
1030: Dim value As Integer=ApiConstant("FlangeFeatureConstants",If(relief="round","seFlangeBendReliefRound","seFlangeBendReliefSquare"))
            stepName="FlangeRelief/Type"
            feature.BendReliefType=value
1033: If CInt(feature.BendReliefType)<>value Then Throw New Exception("Flange relief type did not persist")
        End If
1035: If width>=0 Then
            stepName="FlangeRelief/UseGlobalWidth"
            feature.UseGlobalBendReliefWidth=False
            stepName="FlangeRelief/Width"
            feature.BendReliefWidth=width
1040: If Math.Abs(CDbl(feature.BendReliefWidth)-width)>0.00000001 Then Throw New Exception("Flange relief width did not persist")
        End If
1042: If depth>=0 Then
            feature.UseGlobalBendReliefDepth=False
            stepName="FlangeRelief/Depth"
            feature.BendReliefDepth=depth
1046: If Math.Abs(CDbl(feature.BendReliefDepth)-depth)>0.00000001 Then Throw New Exception("Flange relief depth did not persist")
        End If
1048: If CInt(feature.Status)<>ApiConstant("FeatureStatusConstants","igFeatureOK") Then Throw New Exception("Flange relief edit left unhealthy feature Status=" & feature.Status)
    End Sub

    Private Sub ApplyAppearance(ByVal doc As Object, ByVal target As Object, ByVal color As String, ByVal kind As String)
        stepName="FaceStyles.Add"
1053: Dim parent As String = ""
1054: Dim style As Object=Nothing
        Try
            style=doc.FaceStyles.Item("FixtureBuilderSE_" & color)
        Catch ex As Exception
            style=doc.FaceStyles.Add("FixtureBuilderSE_" & color,parent)
        End Try
1060: Dim red As Single = If(color = "red", CSng(1), CSng(0)), blue As Single = If(color = "blue", CSng(1), CSng(0))
1061: Dim green As Single = If(color = "green", CSng(1), CSng(0))
        stepName="FaceStyle.SetDiffuse"
        style.SetDiffuse(red, green, blue)
        stepName="ApplyAppearance/" & kind
1065: If kind = "model" Then
            ApiType("Body").GetProperty("Style").SetValue(target.Body, style, Nothing)
        ElseIf kind = "occurrence" Then
            ApiType("Occurrence").GetProperty("FaceStyle").SetValue(target, style, Nothing)
        Else
            ApiType("Face").GetProperty("Style").SetValue(target, style, Nothing)
        End If
1072: Dim assigned As Object
1073: If kind="model" Then
            assigned=ApiType("Body").GetProperty("Style").GetValue(target.Body,Nothing)
        ElseIf kind="occurrence" Then
            assigned=ApiType("Occurrence").GetProperty("FaceStyle").GetValue(target,Nothing)
        Else
            assigned=ApiType("Face").GetProperty("Style").GetValue(target,Nothing)
        End If
1080: Dim r, g, b As Single
        assigned.GetDiffuse(r,g,b)
1082: If Math.Abs(r-red) > 0.00001 OrElse Math.Abs(g-green) > 0.00001 OrElse Math.Abs(b-blue) > 0.00001 Then Throw New Exception("Appearance did not retain requested RGB")
    End Sub

    Private Function Dependency(ByVal id As String) As String
        Try
1087: Dim filename As String = Path.Combine(RunFolder, id & ".par")
1088: If Not File.Exists(filename) Then Throw New Exception("Missing successful native dependency " & id)
1089: Return filename
        Catch ex As Exception
1091: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Function
    Private Sub ClearInitialRelations(ByVal occurrence As Object)
        Try
        ' Newly inserted occurrence has no user relations; remove automatic ground.
        For i As Integer = occurrence.Relations3d.Count To 1 Step -1
1099: occurrence.Relations3d.Item(i).Delete()
        Next
        Catch ex As Exception
1102: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
            Throw
        End Try
    End Sub
    Private Function SafeError(ByVal ex As Exception) As String
        While ex.InnerException IsNot Nothing
            ex = ex.InnerException
        End While
1110: Dim message As String = ex.Message
        message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)[A-Z]:\\[^\r\n""<>|]*|\\\\[^\r\n""<>|]+", "<path>")
        message = System.Text.RegularExpressions.Regex.Replace(message, "/(?:[^\s/]+/)+[^\s]*", "<path>")
        For Each value As String In New String() {Environment.UserName, Environment.MachineName}
1114: If value.Length > 0 Then message = System.Text.RegularExpressions.Regex.Replace(message, "(?i)\b" & System.Text.RegularExpressions.Regex.Escape(value) & "\b", "<private>")
        Next
1116: Return message
    End Function

    Private Sub BlankProperties(ByVal doc As Object)
1120: Dim sets As Object = doc.Properties
1121: Dim summary As Object = doc.SummaryInfo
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
1136: If prop Is Nothing Then Continue For
                Try
1138: Dim key As String = CStr(prop.Name).Replace(" ", "").Replace("-", "").ToLowerInvariant()
1139: If New List(Of String)(New String() {"author", "company", "lastauthor", "lastsavedby", "manager", "username", "hardware"}).Contains(key) Then prop.Value = ""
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
1151: Dim low() As Double = {Double.PositiveInfinity, Double.PositiveInfinity, Double.PositiveInfinity}
1152: Dim high() As Double = {Double.NegativeInfinity, Double.NegativeInfinity, Double.NegativeInfinity}
1153: Dim volume As Double = 0, bodies As Integer = 0, faces As Integer = 0, edges As Integer = 0
1154: Dim vertices As New SortedSet(Of String)()
        For i As Integer = 1 To CInt(doc.Models.Count)
1156: Dim body As Object = doc.Models.Item(i).Body
1157: Dim a(2), b(2) As Double
            body.GetExactRange(a, b)
            volume += ExactVolume(body) * 1000000000.0
            bodies += 1
            faces += CInt(body.Faces(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            edges += CInt(body.Edges(ApiConstant("FeatureTopologyQueryTypeConstants", "igQueryAll")).Count)
            For j As Integer=1 To CInt(body.Vertices.Count)
1164: Dim point(2) As Double
                body.Vertices.Item(j).GetPointData(point)
                vertices.Add(String.Join(",",Array.ConvertAll(point,Function(v) Math.Round(v*1000,6).ToString("F6",Globalization.CultureInfo.InvariantCulture))))
            Next
            For k As Integer = 0 To 2
                low(k) = Math.Min(low(k), a(k) * 1000.0)
                high(k) = Math.Max(high(k), b(k) * 1000.0)
            Next
        Next
1173: If bodies = 0 OrElse Double.IsNaN(volume) OrElse Double.IsInfinity(volume) OrElse volume <= 0 Then Throw New Exception("Invalid measured solid volume")
        For k As Integer = 0 To 2
1175: If Double.IsNaN(low(k)) OrElse Double.IsInfinity(low(k)) OrElse Double.IsNaN(high(k)) OrElse Double.IsInfinity(high(k)) OrElse low(k) > high(k) Then Throw New Exception("Invalid measured bounds")
        Next
1177: Dim fingerprint As String
        Using hash As System.Security.Cryptography.SHA256=System.Security.Cryptography.SHA256.Create()
            fingerprint=Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(String.Join(";",vertices))))
        End Using
1181: Return New Dictionary(Of String, Object) From {{"vertex_fingerprint",fingerprint},{"volume", volume}, {"bbox", New Object() {low, high}}, {"size", New Double() {high(0)-low(0), high(1)-low(1), high(2)-low(2)}}, {"bodies", bodies}, {"faces", faces}, {"edges", edges}}
    End Function
    Private acceptedMeasurements As New Dictionary(Of String,Dictionary(Of String,Object))()
    Private Sub MeasureSheet(ByVal doc As Object, ByVal measured As Dictionary(Of String,Object))
1185: Dim settings As New Dictionary(Of String,Object)()
        For Each entry As String() In New String()(){New String(){"thickness","seSheetMetalGlobalMaterialThickness"},New String(){"bend_radius","seSheetMetalGlobalBendRadius"},New String(){"k_factor","seSheetMetalGlobalNeutralFactor"}}
1187: Dim value As Object=Nothing
            doc.GetGlobalParameter(ApiConstant("SheetMetalGlobalConstants",entry(1)),value)
            settings(entry(0))=CDbl(value)*If(entry(0)="k_factor",1,1000)
        Next
        measured("solidworks_sheet")=settings
1192: If CInt(doc.FlatPatternModels.Count)>0 Then
1193: Dim low(2),high(2) As Double
            doc.FlatPatternModels.Item(1).Body.GetExactRange(low,high)
1195: Dim sizes() As Double={(high(0)-low(0))*1000,(high(1)-low(1))*1000,(high(2)-low(2))*1000}
            Array.Sort(sizes)
            measured("flat")=New Double(){sizes(2),sizes(1)}
        End If
    End Sub
    Private Sub CompareTwin(ByVal id As String, ByVal measured As Dictionary(Of String,Object), ByVal expected As Object, ByVal misses As List(Of String))
1201: Dim baseId As String=Nothing
1202: If expected.ContainsKey("differs_from") Then baseId=id.Substring(0,id.Length-1) & CStr(expected("differs_from"))
1203: If expected.ContainsKey("manual") AndAlso (id="P05d" OrElse id="P05f") Then baseId=If(id="P05d","P05c","P05e")
1204: If baseId Is Nothing Then Return
1205: If Not acceptedMeasurements.ContainsKey(baseId) Then
            misses.Add("differs_from: measured missing successful " & baseId & ", expected own base measurement")
            Return
        End If
1209: Dim previous As Dictionary(Of String,Object)=acceptedMeasurements(baseId)
1210: Dim same As Boolean=CDbl(previous("faces"))=CDbl(measured("faces")) AndAlso Math.Abs(CDbl(previous("volume"))-CDbl(measured("volume")))<=Math.Abs(CDbl(previous("volume")))*VolumeTolerance
        For i As Integer=0 To 1
            For k As Integer=0 To 2
1213: If Math.Abs(CDbl(previous("bbox")(i)(k))-CDbl(measured("bbox")(i)(k)))>LengthTolerance Then same=False
            Next
        Next
1216: If CStr(previous("vertex_fingerprint"))<>CStr(measured("vertex_fingerprint")) Then same=False
1217: If same Then misses.Add("differs_from " & baseId & ": measured identical volume=" & measured("volume") & ", faces=" & measured("faces") & " and bounds/vertices; expected changed geometry")
    End Sub

    Private Sub CompareNumber(ByVal misses As List(Of String), ByVal label As String, ByVal actual As Object, ByVal expected As Object, ByVal tolerance As Double)
1221: If expected Is Nothing Then Return
1222: Dim a As Double = CDbl(actual), b As Double = CDbl(expected)
1223: If Double.IsNaN(a) OrElse Double.IsInfinity(a) OrElse Math.Abs(a-b) > tolerance Then misses.Add(label & ": measured " & a.ToString("R", Globalization.CultureInfo.InvariantCulture) & ", expected " & b.ToString("R", Globalization.CultureInfo.InvariantCulture))
    End Sub
    Private Function ImportTemplate(ByVal pattern As String) As String
        ' STEP import needs a template; any installed metric template of the right kind works, ANSI Metric preferred.
1227: Dim root As String = Path.Combine(Path.GetDirectoryName(programFolder), "Template")
1228: If Not Directory.Exists(root) Then Return Nothing
1229: Dim found As New List(Of String)(Directory.GetFiles(root, pattern, SearchOption.AllDirectories))
        found.Sort(StringComparer.OrdinalIgnoreCase)
        For Each candidate As String In found
1232: If candidate.IndexOf("ANSI Metric", StringComparison.OrdinalIgnoreCase) >= 0 Then Return candidate
        Next
1234: Return If(found.Count > 0, found(0), Nothing)
    End Function
    Private Sub Readback(ByVal app As Object, ByVal id As String, ByVal nativeSuffix As String, ByVal row As Dictionary(Of String, Object))
        ' Reopen what was just saved (native, then the STEP translated back in) and compare with the pre-save measurement.
1238: Dim measured As Dictionary(Of String, Object) = CType(row("measured"), Dictionary(Of String, Object))
1239: Dim report As New Dictionary(Of String, Object)()
        For Each suffix As String In New String() {nativeSuffix, ".step"}
1241: Dim doc As Object = Nothing
1242: Dim misses As New List(Of String)()
1243: Dim kind As String = If(suffix = ".step", "STEP", "native")
            Try
1245: stepName = "readback/open " & kind
1246: Dim target As String = Path.Combine(RunFolder, id & suffix)
1247: If suffix = ".step" Then
1248: Dim template As String = ImportTemplate(If(nativeSuffix = ".asm", "*metric assembly.asm", "*metric part.par"))
1249: If template Is Nothing Then
                        report(kind) = "skipped: no installed metric template for STEP import"
                        Continue For
                    End If
1253: doc = app.Documents.OpenWithTemplate(target, template, False)
                Else
1255: doc = app.Documents.Open(target)
                End If
1257: stepName = "readback/measure " & kind
1258: If nativeSuffix = ".asm" Then
                    ' A suppressed or excluded occurrence is not counted by the live session but is stored in the file, so a
                    ' reopened assembly may hold more occurrences, never fewer.
1261: If CInt(doc.Occurrences.Count) < CInt(measured("components")) Then misses.Add(id & " " & kind & " components: measured " & CStr(doc.Occurrences.Count) & ", expected at least " & CStr(measured("components")))
1262: If suffix <> ".step" Then CompareNumber(misses, id & " native relationships", doc.Relations3d.Count, measured("relationships"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"components", CInt(doc.Occurrences.Count)}}
                Else
1265: Dim got As Dictionary(Of String, Object) = MeasurePart(doc)
                    CompareNumber(misses, id & " " & kind & " volume", got("volume"), measured("volume"), Math.Abs(CDbl(measured("volume"))) * 0.0001)
1267: Dim lowGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(0), Double()), highGot As Double() = DirectCast(DirectCast(got("bbox"), Object())(1), Double())
1268: Dim lowWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(0), Double()), highWant As Double() = DirectCast(DirectCast(measured("bbox"), Object())(1), Double())
                    For k As Integer = 0 To 2
                        CompareNumber(misses, id & " " & kind & " bbox low[" & CStr(k) & "]", lowGot(k), lowWant(k), 0.01)
                        CompareNumber(misses, id & " " & kind & " bbox high[" & CStr(k) & "]", highGot(k), highWant(k), 0.01)
                    Next
1273: If suffix <> ".step" Then CompareNumber(misses, id & " native faces", got("faces"), measured("faces"), 0)
                    report(kind) = New Dictionary(Of String, Object) From {{"volume", got("volume")}, {"bbox", got("bbox")}, {"faces", got("faces")}}
                End If
            Finally
1277: If doc IsNot Nothing Then doc.Close(False, System.Reflection.Missing.Value, False)
            End Try
1279: If misses.Count > 0 Then Throw New Exception("saved " & kind & " readback differs: " & String.Join("; ", misses.ToArray()))
        Next
        row("readback") = report
    End Sub
    Private Function CompareExpected(ByVal measured As Dictionary(Of String, Object), ByVal expected As Object) As List(Of String)
1284: Dim misses As New List(Of String)()
1285: If expected.ContainsKey("volume") AndAlso expected("volume") IsNot Nothing Then CompareNumber(misses, "volume", measured("volume"), expected("volume"), Math.Abs(CDbl(expected("volume"))) * VolumeTolerance)
1286: If expected.ContainsKey("bbox") AndAlso expected("bbox") IsNot Nothing Then
            For i As Integer = 0 To 1
                For k As Integer = 0 To 2
                    CompareNumber(misses, "bbox[" & i & "][" & k & "]", measured("bbox")(i)(k), expected("bbox")(i)(k), LengthTolerance)
                Next
            Next
        End If
1293: If expected.ContainsKey("size") AndAlso expected("size") IsNot Nothing Then
            For k As Integer = 0 To 2
                CompareNumber(misses, "size[" & k & "]", measured("size")(k), expected("size")(k), LengthTolerance)
            Next
        End If
        For Each key As String In New String() {"bodies", "faces", "edges"}
1299: If expected.ContainsKey(key) Then CompareNumber(misses, key, measured(key), expected(key), 0)
        Next
1301: If expected.ContainsKey("solidworks_sheet") Then
1302: If Not measured.ContainsKey("solidworks_sheet") Then
                misses.Add("sheet settings: measured missing, expected native sheet settings")
            Else
                For Each key As String In New String(){"thickness","bend_radius","k_factor"}
1306: If expected("solidworks_sheet").ContainsKey(key) Then CompareNumber(misses,"sheet." & key,measured("solidworks_sheet")(key),expected("solidworks_sheet")(key),If(key="k_factor",0.00000001,LengthTolerance))
                Next
            End If
        End If
1310: If expected.ContainsKey("flat") AndAlso expected("flat") IsNot Nothing Then
1311: If Not measured.ContainsKey("flat") Then
                misses.Add("flat: measured missing, expected flat dimensions")
            Else
                For k As Integer=0 To 1
                    CompareNumber(misses,"flat[" & k & "]",measured("flat")(k),expected("flat")(k),LengthTolerance)
                Next
            End If
        End If
1319: Return misses
    End Function

    Public Sub Run(ByVal output As String, ByVal payload As String)
1323: Dim app As Object = System.Runtime.InteropServices.Marshal.GetActiveObject("SolidEdge.Application")
1324: Dim oldAlerts As Boolean = CBool(app.DisplayAlerts)
1325: Dim serializer As New JavaScriptSerializer()
        serializer.MaxJsonLength = Integer.MaxValue
1327: Dim rows As New List(Of Object)()
        acceptedMeasurements.Clear()
        Try
            app.DisplayAlerts = False
1331: Dim version As String = CStr(app.Version)
1332: Dim parts As String() = version.Split("."c)
1333: If parts.Length <> 4 Then Throw New Exception("Expected Solid Edge aa.bb.cc.dd version")
1334: Dim build As String = parts(2) & "." & parts(3)
            ' Never reuse, empty or overwrite an existing folder: take the first free build_solidedge-<version>[-n].
1336: Dim stem As String = "build_solidedge-SolidEdge-" & BuilderVersion
1337: Dim attempt As Integer = 1
            Do
                RunFolder = Path.Combine(output, If(attempt = 1, stem, stem & "-" & CStr(attempt)))
1340: If Not Directory.Exists(RunFolder) AndAlso Not File.Exists(RunFolder) AndAlso Not File.Exists(RunFolder & ".zip") Then Exit Do
                attempt += 1
            Loop
            Directory.CreateDirectory(RunFolder)
            RunFolder = Path.GetFullPath(RunFolder)
            LogMessage("Output folder: " & RunFolder)
            For Each design As Object In CType(serializer.DeserializeObject(payload), Object())
1347: Dim id As String = CStr(design("id"))
                currentRecipe=id
1349: Dim row As New Dictionary(Of String, Object) From {{"id", id}, {"app", "SolidEdge"}, {"version", version}, {"build", build}, {"output", System.IO.Path.GetFileName(RunFolder)}, {"status", "not_scripted"}, {"error", CStr(design("why_not"))}, {"files", New String() {}}, {"seconds", 0.0}}
1350: Dim nativeSuffix As String = CStr(design("suffix"))
1351: Dim clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
1352: Dim doc As Object = Nothing
                Try
1354: If CBool(design("scripted")) Then
1355: stepName = "Documents.Add"
1356: doc = app.Documents.Add(CStr(design("progid")))
1357: stepName = "ModelingMode"
1358: If CStr(design("suffix")) <> ".asm" Then doc.ModelingMode = 2
1359: stepName = "runtime interop"
                        InitializeInterop(app)
1361: If nativeSuffix=".asm" Then
                            stepName="privacy/initial assembly save"
1363: BlankProperties(doc)
1364: doc.SaveAs(Path.Combine(RunFolder,id & nativeSuffix))
                        End If
1366: BuildDesign(doc, id)
1367: If nativeSuffix=".asm" Then row("measured")=New Dictionary(Of String,Object) From {{"components",CInt(doc.Occurrences.Count)},{"relationships",CInt(doc.Relations3d.Count)},{"joints",jointRecords.ToArray()}}
1368: stepName = "measure/expect"
1369: If nativeSuffix <> ".asm" Then
1370: Dim measured As Dictionary(Of String, Object) = MeasurePart(doc)
1371: If nativeSuffix=".psm" Then MeasureSheet(doc,measured)
                            row("measured") = measured
1373: Dim misses As List(Of String) = CompareExpected(measured, design("expect"))
                            CompareTwin(id,measured,design("expect"),misses)
                            row("mismatches") = misses
1376: If misses.Count > 0 Then
                                row("status") = "fail"
1378: Throw New Exception(String.Join("; ", misses.ToArray()))
                            End If
                        End If
1381: stepName = "privacy/native"
1382: BlankProperties(doc)
1383: stepName = "SaveAs/native"
1384: doc.SaveAs(Path.Combine(RunFolder, id & nativeSuffix))
1385: stepName = "privacy/STEP"
1386: BlankProperties(doc)
1387: stepName = "SaveAs/STEP"
1388: doc.SaveAs(Path.Combine(RunFolder, id & ".step"))
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
1390: Dim saved As New FileInfo(Path.Combine(RunFolder, id & suffix))
1391: If Not saved.Exists OrElse saved.Length = 0 Then Throw New Exception("Save did not produce " & id & suffix)
                        Next
                        row("status") = "ok"
                        row("error") = ""
                        row("files") = New String() {id & nativeSuffix, id & ".step"}
1396: If nativeSuffix<>".asm" Then acceptedMeasurements(id)=CType(row("measured"),Dictionary(Of String,Object))
                    End If
                Catch ex As Exception
                    LogDispatchFailure(ex, stepName)
1400: Dim location As Integer = Erl()
1401: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1402: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                    File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
1404: If CStr(row("status")) <> "fail" Then row("status") = If(ex.Data.Contains("ExpectationMismatch"),"fail","failed")
1405: If nativeSuffix=".asm" Then row("joints")=jointRecords.ToArray()
                    row("error") = errorText
                Finally
1408: If doc IsNot Nothing Then
                        Try
1410: stepName = "Close"
1411: doc.Close(False, System.Reflection.Missing.Value, False)
                        Catch ex As Exception
1413: Dim errorText As String = id & ": Close: line " & CStr(Erl()) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = If(CStr(row("error")) = "", errorText, CStr(row("error")) & "; " & errorText)
                        End Try
                    End If
1419: If CStr(row("status")) = "ok" Then
                        Try
                            Readback(app, id, nativeSuffix, row)
                        Catch ex As Exception
1423: Dim location As Integer = Erl()
1424: If ex.Data.Contains("FixtureLine") Then location = CInt(ex.Data("FixtureLine"))
1425: Dim errorText As String = id & ": " & stepName & ": line " & CStr(location) & ": " & SafeError(ex)
                            File.AppendAllText(Path.Combine(RunFolder, "FixtureBuilder.log"), errorText & Environment.NewLine)
                            row("status") = "failed"
                            row("error") = errorText
                        End Try
                    End If
1431: If CStr(row("status")) = "failed" OrElse CStr(row("status")) = "fail" Then
                        ' Close first: Windows may lock a partially saved document.
                        For Each suffix As String In New String() {nativeSuffix, ".step"}
                            Try
                                File.Delete(Path.Combine(RunFolder, id & suffix))
                            Catch ex As Exception
1437: Dim errorText As String = id & ": cleanup: line " & CStr(Erl()) & ": " & SafeError(ex)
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
1459: Dim arc10, arc6, arc8, axial18, axis12, axisline11, chamfer14, chamfer15, chamfer16, circle10, circle14, circle15, circle16, circle4, circle5, componentmodel12, componentmodel15, componentmodel19, componentmodel22, componentmodel6, componentmodel9, corner13, diagnostic13, diagnostic16, dimension11, dimension12, dimension13, dimension14, dimension15, dimension16, dimension17, dimension19, dimension20, dimension21, dimension22, dimension5, dimension6, dimension7, dimension8, dimension9, edge10, edge12, edge13, edge14, edge15, edge16, edge26, edge27, edge28, edge29, edge7, extent13, face10, face12, face13, face14, face15, face16, face17, face19, face20, face23, face7, face9, feature10, feature12, feature14, feature16, feature18, feature19, feature22, feature24, feature8, feature9, filename1, filename4, flange14, flange17, ground3, ground6, hem17, hole16, hole19, hole20, hole24, hole26, holedata15, holedata18, holedata19, holedata23, holedata25, line10, line11, line12, line13, line14, line15, line16, line17, line18, line19, line20, line4, line5, line6, line7, line8, line9, mirror27, mirror28, mirror33, model, occurrence2, occurrence5, path1, pattern19, pattern22, pattern23, plane1, plane10, plane11, plane12, plane13, plane14, plane18, plane2, plane20, plane21, plane22, plane24, plane25, plane26, plane27, plane3, plane32, plane4, plane5, point13, point16, point17, point21, point23, profile12, profile13, profile14, profile15, profile16, profile20, profile22, profile3, profile4, profile7, ps11, ps12, ps13, ps14, ps15, ps19, ps2, ps21, ps3, ps6, reference11, reference14, reference17, reference21, reference24, reference8, relation12, relation25, round13, round14, round15, round16, round17, round30, thinwall13, validation10, validation12, validation14, validation16, validation17, validation18, validation21, validation22, validation23, validation24, validation6, validation7, validation8, vertex14, vertex15, volume11, volume12, volume13, volume14, volume15, volume16, volume17, volume18, volume20, volume21, volume23, volume24, volume25, volume27, volume28, volume29, volume31, volume34, volume7, volume8, volume9, width114, width215 As Object
1460: Dim array1, array10, array100, array101, array102, array103, array104, array105, array106, array107, array108, array109, array11, array110, array111, array112, array113, array114, array115, array116, array117, array118, array119, array12, array120, array121, array122, array123, array124, array125, array126, array127, array128, array129, array13, array130, array131, array132, array133, array134, array135, array136, array137, array138, array139, array14, array140, array141, array142, array143, array144, array145, array146, array147, array148, array149, array15, array150, array151, array152, array153, array154, array155, array156, array157, array158, array159, array16, array160, array161, array162, array163, array164, array165, array166, array167, array17, array18, array19, array2, array20, array21, array22, array23, array24, array25, array26, array27, array28, array29, array3, array30, array31, array32, array33, array34, array35, array36, array37, array38, array39, array4, array40, array41, array42, array43, array44, array45, array46, array47, array48, array49, array5, array50, array51, array52, array53, array54, array55, array56, array57, array58, array59, array6, array60, array61, array62, array63, array64, array65, array66, array67, array68, array69, array7, array70, array71, array72, array73, array74, array75, array76, array77, array78, array79, array8, array80, array81, array82, array83, array84, array85, array86, array87, array88, array89, array9, array90, array91, array92, array93, array94, array95, array96, array97, array98, array99 As Array
        Try
        flangeDiagnosticText = ""
        jointRecords.Clear()
        Select Case id
            Case "P01a"
1466: stepName = "helpers.BasePlane"
1467: plane1 = BasePlane(doc, "XY")
1468: stepName = "doc.ProfileSets.Add"
1469: ps2 = doc.ProfileSets.Add()
1470: stepName = "ps2.Profiles.Add"
1471: profile3 = ps2.Profiles.Add(plane1)
1472: stepName = "profile3.Lines2d.AddBy2Points"
1473: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1474: stepName = "profile3.Lines2d.AddBy2Points"
1475: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1476: stepName = "profile3.Lines2d.AddBy2Points"
1477: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1478: stepName = "profile3.Lines2d.AddBy2Points"
1479: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1480: stepName = "profile3.Relations2d.AddKeypoint"
1481: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1482: stepName = "profile3.Relations2d.AddKeypoint"
1483: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1484: stepName = "profile3.Relations2d.AddKeypoint"
1485: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1486: stepName = "profile3.Relations2d.AddKeypoint"
1487: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1488: stepName = "profile3.Relations2d.AddFix"
1489: profile3.Relations2d.AddFix(line4)
1490: stepName = "profile3.Relations2d.AddFix"
1491: profile3.Relations2d.AddFix(line6)
1492: stepName = "profile3.Dimensions.Constraint"
1493: profile3.Dimensions.Constraint = False
1494: stepName = "profile3.Dimensions.AddLength"
1495: dimension8 = profile3.Dimensions.AddLength(line4)
1496: stepName = "profile3.Dimensions.AddLength"
1497: dimension9 = profile3.Dimensions.AddLength(line5)
1498: stepName = "profile3.End"
1499: validation10 = profile3.[End](12)
1500: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1501: stepName = "profile3.Visible"
1502: profile3.Visible = False
1503: stepName = "helpers.BodyVolume"
1504: volume11 = BodyVolume(doc)
1505: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1506: array1 = TypedArray("Profile", New Object() {profile3})
1507: model = doc.Models.AddFiniteExtrudedProtrusion(1, array1, PlaneSide(plane1, 2, 2), 0.01)
1508: stepName = "helpers.CheckFeature"
1509: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1510: stepName = "model.ExtrudedProtrusions.Item"
1511: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P01b"
1513: stepName = "helpers.BasePlane"
1514: plane1 = BasePlane(doc, "XY")
1515: stepName = "doc.ProfileSets.Add"
1516: ps2 = doc.ProfileSets.Add()
1517: stepName = "ps2.Profiles.Add"
1518: profile3 = ps2.Profiles.Add(plane1)
1519: stepName = "profile3.Lines2d.AddBy2Points"
1520: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1521: stepName = "profile3.Lines2d.AddBy2Points"
1522: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1523: stepName = "profile3.Lines2d.AddBy2Points"
1524: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1525: stepName = "profile3.Lines2d.AddBy2Points"
1526: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1527: stepName = "profile3.Relations2d.AddKeypoint"
1528: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1529: stepName = "profile3.Relations2d.AddKeypoint"
1530: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1531: stepName = "profile3.Relations2d.AddKeypoint"
1532: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1533: stepName = "profile3.Relations2d.AddKeypoint"
1534: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1535: stepName = "profile3.Relations2d.AddFix"
1536: profile3.Relations2d.AddFix(line4)
1537: stepName = "profile3.Relations2d.AddFix"
1538: profile3.Relations2d.AddFix(line6)
1539: stepName = "profile3.Dimensions.Constraint"
1540: profile3.Dimensions.Constraint = False
1541: stepName = "profile3.Dimensions.AddLength"
1542: dimension8 = profile3.Dimensions.AddLength(line4)
1543: stepName = "profile3.Dimensions.AddLength"
1544: dimension9 = profile3.Dimensions.AddLength(line5)
1545: stepName = "profile3.End"
1546: validation10 = profile3.[End](12)
1547: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1548: stepName = "profile3.Visible"
1549: profile3.Visible = False
1550: stepName = "helpers.BodyVolume"
1551: volume11 = BodyVolume(doc)
1552: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1553: array2 = TypedArray("Profile", New Object() {profile3})
1554: model = doc.Models.AddFiniteExtrudedProtrusion(1, array2, PlaneSide(plane1, 2, 2), 0.012)
1555: stepName = "helpers.CheckFeature"
1556: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1557: stepName = "model.ExtrudedProtrusions.Item"
1558: feature12 = model.ExtrudedProtrusions.Item(1)
            Case "P02a"
1560: stepName = "helpers.BasePlane"
1561: plane1 = BasePlane(doc, "XZ")
1562: stepName = "doc.ProfileSets.Add"
1563: ps2 = doc.ProfileSets.Add()
1564: stepName = "ps2.Profiles.Add"
1565: profile3 = ps2.Profiles.Add(plane1)
1566: stepName = "profile3.Lines2d.AddBy2Points"
1567: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1568: stepName = "profile3.Lines2d.AddBy2Points"
1569: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1570: stepName = "profile3.Lines2d.AddBy2Points"
1571: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1572: stepName = "profile3.Lines2d.AddBy2Points"
1573: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
1574: stepName = "profile3.Relations2d.AddKeypoint"
1575: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1576: stepName = "profile3.Relations2d.AddKeypoint"
1577: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1578: stepName = "profile3.Relations2d.AddKeypoint"
1579: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1580: stepName = "profile3.Relations2d.AddKeypoint"
1581: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1582: stepName = "profile3.Relations2d.AddFix"
1583: profile3.Relations2d.AddFix(line4)
1584: stepName = "profile3.Relations2d.AddFix"
1585: profile3.Relations2d.AddFix(line6)
1586: stepName = "profile3.Dimensions.Constraint"
1587: profile3.Dimensions.Constraint = False
1588: stepName = "profile3.Dimensions.AddLength"
1589: dimension8 = profile3.Dimensions.AddLength(line4)
1590: stepName = "profile3.Dimensions.AddLength"
1591: dimension9 = profile3.Dimensions.AddLength(line5)
1592: stepName = "profile3.End"
1593: validation10 = profile3.[End](12)
1594: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1595: stepName = "profile3.Visible"
1596: profile3.Visible = False
1597: stepName = "profile3.Lines2d.AddBy2Points"
1598: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1599: stepName = "profile3.SetAxisOfRevolution"
1600: axis12 = profile3.SetAxisOfRevolution(axisline11)
1601: stepName = "helpers.BodyVolume"
1602: volume13 = BodyVolume(doc)
1603: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1604: array3 = TypedArray("Profile", New Object() {profile3})
1605: model = doc.Models.AddFiniteRevolvedProtrusion(1, array3, axis12, 2, 6.283185307179586)
1606: stepName = "helpers.CheckFeature"
1607: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1608: stepName = "model.RevolvedProtrusions.Item"
1609: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P02b"
1611: stepName = "helpers.BasePlane"
1612: plane1 = BasePlane(doc, "XZ")
1613: stepName = "doc.ProfileSets.Add"
1614: ps2 = doc.ProfileSets.Add()
1615: stepName = "ps2.Profiles.Add"
1616: profile3 = ps2.Profiles.Add(plane1)
1617: stepName = "profile3.Lines2d.AddBy2Points"
1618: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
1619: stepName = "profile3.Lines2d.AddBy2Points"
1620: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
1621: stepName = "profile3.Lines2d.AddBy2Points"
1622: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
1623: stepName = "profile3.Lines2d.AddBy2Points"
1624: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
1625: stepName = "profile3.Relations2d.AddKeypoint"
1626: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1627: stepName = "profile3.Relations2d.AddKeypoint"
1628: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1629: stepName = "profile3.Relations2d.AddKeypoint"
1630: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1631: stepName = "profile3.Relations2d.AddKeypoint"
1632: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1633: stepName = "profile3.Relations2d.AddFix"
1634: profile3.Relations2d.AddFix(line4)
1635: stepName = "profile3.Relations2d.AddFix"
1636: profile3.Relations2d.AddFix(line6)
1637: stepName = "profile3.Dimensions.Constraint"
1638: profile3.Dimensions.Constraint = False
1639: stepName = "profile3.Dimensions.AddLength"
1640: dimension8 = profile3.Dimensions.AddLength(line4)
1641: stepName = "profile3.Dimensions.AddLength"
1642: dimension9 = profile3.Dimensions.AddLength(line5)
1643: stepName = "profile3.End"
1644: validation10 = profile3.[End](12)
1645: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1646: stepName = "profile3.Visible"
1647: profile3.Visible = False
1648: stepName = "profile3.Lines2d.AddBy2Points"
1649: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
1650: stepName = "profile3.SetAxisOfRevolution"
1651: axis12 = profile3.SetAxisOfRevolution(axisline11)
1652: stepName = "helpers.BodyVolume"
1653: volume13 = BodyVolume(doc)
1654: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
1655: array4 = TypedArray("Profile", New Object() {profile3})
1656: model = doc.Models.AddFiniteRevolvedProtrusion(1, array4, axis12, 2, 4.71238898038469)
1657: stepName = "helpers.CheckFeature"
1658: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
1659: stepName = "model.RevolvedProtrusions.Item"
1660: feature14 = model.RevolvedProtrusions.Item(1)
            Case "P03a"
1662: stepName = "helpers.BasePlane"
1663: plane1 = BasePlane(doc, "XY")
1664: stepName = "doc.ProfileSets.Add"
1665: ps2 = doc.ProfileSets.Add()
1666: stepName = "ps2.Profiles.Add"
1667: profile3 = ps2.Profiles.Add(plane1)
1668: stepName = "profile3.Lines2d.AddBy2Points"
1669: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1670: stepName = "profile3.Lines2d.AddBy2Points"
1671: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1672: stepName = "profile3.Lines2d.AddBy2Points"
1673: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1674: stepName = "profile3.Lines2d.AddBy2Points"
1675: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1676: stepName = "profile3.Relations2d.AddKeypoint"
1677: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1678: stepName = "profile3.Relations2d.AddKeypoint"
1679: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1680: stepName = "profile3.Relations2d.AddKeypoint"
1681: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1682: stepName = "profile3.Relations2d.AddKeypoint"
1683: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1684: stepName = "profile3.Relations2d.AddFix"
1685: profile3.Relations2d.AddFix(line4)
1686: stepName = "profile3.Relations2d.AddFix"
1687: profile3.Relations2d.AddFix(line6)
1688: stepName = "profile3.Dimensions.Constraint"
1689: profile3.Dimensions.Constraint = False
1690: stepName = "profile3.Dimensions.AddLength"
1691: dimension8 = profile3.Dimensions.AddLength(line4)
1692: stepName = "profile3.Dimensions.AddLength"
1693: dimension9 = profile3.Dimensions.AddLength(line5)
1694: stepName = "profile3.End"
1695: validation10 = profile3.[End](12)
1696: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1697: stepName = "profile3.Visible"
1698: profile3.Visible = False
1699: stepName = "helpers.BodyVolume"
1700: volume11 = BodyVolume(doc)
1701: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1702: array5 = TypedArray("Profile", New Object() {profile3})
1703: model = doc.Models.AddFiniteExtrudedProtrusion(1, array5, PlaneSide(plane1, 2, 2), 0.01)
1704: stepName = "helpers.CheckFeature"
1705: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1706: stepName = "model.ExtrudedProtrusions.Item"
1707: feature12 = model.ExtrudedProtrusions.Item(1)
1708: stepName = "helpers.FaceAt"
1709: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1710: stepName = "doc.RefPlanes.AddParallelByDistance"
1711: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1712: stepName = "doc.ProfileSets.Add"
1713: ps15 = doc.ProfileSets.Add()
1714: stepName = "ps15.Profiles.Add"
1715: profile16 = ps15.Profiles.Add(plane14)
1716: stepName = "profile16.Holes2d.Add"
1717: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1718: stepName = "profile16.End"
1719: validation18 = profile16.[End](1)
1720: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1721: stepName = "profile16.Visible"
1722: profile16.Visible = False
1723: stepName = "doc.HoleDataCollection.Add"
1724: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.005, 0.0, 0.0, 0.0, 0.0, 0)
1725: stepName = "helpers.BodyVolume"
1726: volume21 = BodyVolume(doc)
1727: stepName = "model.Holes.AddThroughAll"
1728: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1729: stepName = "helpers.CheckFeature"
1730: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P03b"
1732: stepName = "helpers.BasePlane"
1733: plane1 = BasePlane(doc, "XY")
1734: stepName = "doc.ProfileSets.Add"
1735: ps2 = doc.ProfileSets.Add()
1736: stepName = "ps2.Profiles.Add"
1737: profile3 = ps2.Profiles.Add(plane1)
1738: stepName = "profile3.Lines2d.AddBy2Points"
1739: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1740: stepName = "profile3.Lines2d.AddBy2Points"
1741: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1742: stepName = "profile3.Lines2d.AddBy2Points"
1743: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1744: stepName = "profile3.Lines2d.AddBy2Points"
1745: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1746: stepName = "profile3.Relations2d.AddKeypoint"
1747: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1748: stepName = "profile3.Relations2d.AddKeypoint"
1749: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1750: stepName = "profile3.Relations2d.AddKeypoint"
1751: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1752: stepName = "profile3.Relations2d.AddKeypoint"
1753: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1754: stepName = "profile3.Relations2d.AddFix"
1755: profile3.Relations2d.AddFix(line4)
1756: stepName = "profile3.Relations2d.AddFix"
1757: profile3.Relations2d.AddFix(line6)
1758: stepName = "profile3.Dimensions.Constraint"
1759: profile3.Dimensions.Constraint = False
1760: stepName = "profile3.Dimensions.AddLength"
1761: dimension8 = profile3.Dimensions.AddLength(line4)
1762: stepName = "profile3.Dimensions.AddLength"
1763: dimension9 = profile3.Dimensions.AddLength(line5)
1764: stepName = "profile3.End"
1765: validation10 = profile3.[End](12)
1766: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1767: stepName = "profile3.Visible"
1768: profile3.Visible = False
1769: stepName = "helpers.BodyVolume"
1770: volume11 = BodyVolume(doc)
1771: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1772: array6 = TypedArray("Profile", New Object() {profile3})
1773: model = doc.Models.AddFiniteExtrudedProtrusion(1, array6, PlaneSide(plane1, 2, 2), 0.01)
1774: stepName = "helpers.CheckFeature"
1775: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1776: stepName = "model.ExtrudedProtrusions.Item"
1777: feature12 = model.ExtrudedProtrusions.Item(1)
1778: stepName = "helpers.FaceAt"
1779: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
1780: stepName = "doc.RefPlanes.AddParallelByDistance"
1781: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
1782: stepName = "doc.ProfileSets.Add"
1783: ps15 = doc.ProfileSets.Add()
1784: stepName = "ps15.Profiles.Add"
1785: profile16 = ps15.Profiles.Add(plane14)
1786: stepName = "profile16.Holes2d.Add"
1787: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.01, 0), Coordinate(profile16, 0.0, 0.0, 0.01, 1))
1788: stepName = "profile16.End"
1789: validation18 = profile16.[End](1)
1790: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
1791: stepName = "profile16.Visible"
1792: profile16.Visible = False
1793: stepName = "doc.HoleDataCollection.Add"
1794: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igCounterboreHole"), 0.005, 0.009, 0.003, 0.0, 0.0, 0)
1795: stepName = "helpers.BodyVolume"
1796: volume21 = BodyVolume(doc)
1797: stepName = "model.Holes.AddThroughAll"
1798: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
1799: stepName = "helpers.CheckFeature"
1800: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
            Case "P04a"
1802: stepName = "helpers.BasePlane"
1803: plane1 = BasePlane(doc, "XY")
1804: stepName = "doc.ProfileSets.Add"
1805: ps2 = doc.ProfileSets.Add()
1806: stepName = "ps2.Profiles.Add"
1807: profile3 = ps2.Profiles.Add(plane1)
1808: stepName = "profile3.Lines2d.AddBy2Points"
1809: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1810: stepName = "profile3.Lines2d.AddBy2Points"
1811: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1812: stepName = "profile3.Lines2d.AddBy2Points"
1813: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1814: stepName = "profile3.Lines2d.AddBy2Points"
1815: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1816: stepName = "profile3.Relations2d.AddKeypoint"
1817: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1818: stepName = "profile3.Relations2d.AddKeypoint"
1819: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1820: stepName = "profile3.Relations2d.AddKeypoint"
1821: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1822: stepName = "profile3.Relations2d.AddKeypoint"
1823: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1824: stepName = "profile3.Relations2d.AddFix"
1825: profile3.Relations2d.AddFix(line4)
1826: stepName = "profile3.Relations2d.AddFix"
1827: profile3.Relations2d.AddFix(line6)
1828: stepName = "profile3.Dimensions.Constraint"
1829: profile3.Dimensions.Constraint = False
1830: stepName = "profile3.Dimensions.AddLength"
1831: dimension8 = profile3.Dimensions.AddLength(line4)
1832: stepName = "profile3.Dimensions.AddLength"
1833: dimension9 = profile3.Dimensions.AddLength(line5)
1834: stepName = "profile3.End"
1835: validation10 = profile3.[End](12)
1836: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1837: stepName = "profile3.Visible"
1838: profile3.Visible = False
1839: stepName = "helpers.BodyVolume"
1840: volume11 = BodyVolume(doc)
1841: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1842: array7 = TypedArray("Profile", New Object() {profile3})
1843: model = doc.Models.AddFiniteExtrudedProtrusion(1, array7, PlaneSide(plane1, 2, 2), 0.01)
1844: stepName = "helpers.CheckFeature"
1845: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1846: stepName = "model.ExtrudedProtrusions.Item"
1847: feature12 = model.ExtrudedProtrusions.Item(1)
1848: stepName = "helpers.EdgeAt"
1849: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1850: stepName = "helpers.BodyVolume"
1851: volume15 = BodyVolume(doc)
1852: stepName = "model.Rounds.Add"
1853: array8 = TypedArray("Edge", New Object() {edge13})
1854: array9 = TypedArray("Double", New Object() {0.002})
1855: round14 = model.Rounds.Add(1, array8, array9)
1856: stepName = "helpers.CheckFeature"
1857: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04b"
1859: stepName = "helpers.BasePlane"
1860: plane1 = BasePlane(doc, "XY")
1861: stepName = "doc.ProfileSets.Add"
1862: ps2 = doc.ProfileSets.Add()
1863: stepName = "ps2.Profiles.Add"
1864: profile3 = ps2.Profiles.Add(plane1)
1865: stepName = "profile3.Lines2d.AddBy2Points"
1866: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1867: stepName = "profile3.Lines2d.AddBy2Points"
1868: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1869: stepName = "profile3.Lines2d.AddBy2Points"
1870: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1871: stepName = "profile3.Lines2d.AddBy2Points"
1872: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1873: stepName = "profile3.Relations2d.AddKeypoint"
1874: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1875: stepName = "profile3.Relations2d.AddKeypoint"
1876: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1877: stepName = "profile3.Relations2d.AddKeypoint"
1878: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1879: stepName = "profile3.Relations2d.AddKeypoint"
1880: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1881: stepName = "profile3.Relations2d.AddFix"
1882: profile3.Relations2d.AddFix(line4)
1883: stepName = "profile3.Relations2d.AddFix"
1884: profile3.Relations2d.AddFix(line6)
1885: stepName = "profile3.Dimensions.Constraint"
1886: profile3.Dimensions.Constraint = False
1887: stepName = "profile3.Dimensions.AddLength"
1888: dimension8 = profile3.Dimensions.AddLength(line4)
1889: stepName = "profile3.Dimensions.AddLength"
1890: dimension9 = profile3.Dimensions.AddLength(line5)
1891: stepName = "profile3.End"
1892: validation10 = profile3.[End](12)
1893: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1894: stepName = "profile3.Visible"
1895: profile3.Visible = False
1896: stepName = "helpers.BodyVolume"
1897: volume11 = BodyVolume(doc)
1898: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1899: array10 = TypedArray("Profile", New Object() {profile3})
1900: model = doc.Models.AddFiniteExtrudedProtrusion(1, array10, PlaneSide(plane1, 2, 2), 0.01)
1901: stepName = "helpers.CheckFeature"
1902: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1903: stepName = "model.ExtrudedProtrusions.Item"
1904: feature12 = model.ExtrudedProtrusions.Item(1)
1905: stepName = "helpers.EdgeAt"
1906: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1907: stepName = "helpers.BodyVolume"
1908: volume15 = BodyVolume(doc)
1909: stepName = "model.Rounds.Add"
1910: array11 = TypedArray("Edge", New Object() {edge13})
1911: array12 = TypedArray("Double", New Object() {0.003})
1912: round14 = model.Rounds.Add(1, array11, array12)
1913: stepName = "helpers.CheckFeature"
1914: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "P04c"
1916: stepName = "helpers.BasePlane"
1917: plane1 = BasePlane(doc, "XY")
1918: stepName = "doc.ProfileSets.Add"
1919: ps2 = doc.ProfileSets.Add()
1920: stepName = "ps2.Profiles.Add"
1921: profile3 = ps2.Profiles.Add(plane1)
1922: stepName = "profile3.Lines2d.AddBy2Points"
1923: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1924: stepName = "profile3.Lines2d.AddBy2Points"
1925: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1926: stepName = "profile3.Lines2d.AddBy2Points"
1927: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1928: stepName = "profile3.Lines2d.AddBy2Points"
1929: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1930: stepName = "profile3.Relations2d.AddKeypoint"
1931: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1932: stepName = "profile3.Relations2d.AddKeypoint"
1933: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1934: stepName = "profile3.Relations2d.AddKeypoint"
1935: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1936: stepName = "profile3.Relations2d.AddKeypoint"
1937: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1938: stepName = "profile3.Relations2d.AddFix"
1939: profile3.Relations2d.AddFix(line4)
1940: stepName = "profile3.Relations2d.AddFix"
1941: profile3.Relations2d.AddFix(line6)
1942: stepName = "profile3.Dimensions.Constraint"
1943: profile3.Dimensions.Constraint = False
1944: stepName = "profile3.Dimensions.AddLength"
1945: dimension8 = profile3.Dimensions.AddLength(line4)
1946: stepName = "profile3.Dimensions.AddLength"
1947: dimension9 = profile3.Dimensions.AddLength(line5)
1948: stepName = "profile3.End"
1949: validation10 = profile3.[End](12)
1950: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
1951: stepName = "profile3.Visible"
1952: profile3.Visible = False
1953: stepName = "helpers.BodyVolume"
1954: volume11 = BodyVolume(doc)
1955: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
1956: array13 = TypedArray("Profile", New Object() {profile3})
1957: model = doc.Models.AddFiniteExtrudedProtrusion(1, array13, PlaneSide(plane1, 2, 2), 0.01)
1958: stepName = "helpers.CheckFeature"
1959: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
1960: stepName = "model.ExtrudedProtrusions.Item"
1961: feature12 = model.ExtrudedProtrusions.Item(1)
1962: stepName = "helpers.EdgeAt"
1963: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
1964: stepName = "helpers.EdgeAt"
1965: edge14 = EdgeAt(model, -0.01, 0.015, 0.005, 2)
1966: stepName = "helpers.BodyVolume"
1967: volume16 = BodyVolume(doc)
1968: stepName = "model.Rounds.Add"
1969: array14 = TypedArray("Edge", New Object() {edge13, edge14})
1970: array15 = TypedArray("Double", New Object() {0.002, 0.002})
1971: round15 = model.Rounds.Add(2, array14, array15)
1972: stepName = "helpers.CheckFeature"
1973: CheckFeature(doc, round15, volume16, "change", "model.Rounds.Add", False)
            Case "P04d"
1975: stepName = "helpers.BasePlane"
1976: plane1 = BasePlane(doc, "XY")
1977: stepName = "doc.ProfileSets.Add"
1978: ps2 = doc.ProfileSets.Add()
1979: stepName = "ps2.Profiles.Add"
1980: profile3 = ps2.Profiles.Add(plane1)
1981: stepName = "profile3.Lines2d.AddBy2Points"
1982: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
1983: stepName = "profile3.Lines2d.AddBy2Points"
1984: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
1985: stepName = "profile3.Lines2d.AddBy2Points"
1986: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
1987: stepName = "profile3.Lines2d.AddBy2Points"
1988: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
1989: stepName = "profile3.Relations2d.AddKeypoint"
1990: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
1991: stepName = "profile3.Relations2d.AddKeypoint"
1992: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
1993: stepName = "profile3.Relations2d.AddKeypoint"
1994: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
1995: stepName = "profile3.Relations2d.AddKeypoint"
1996: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
1997: stepName = "profile3.Relations2d.AddFix"
1998: profile3.Relations2d.AddFix(line4)
1999: stepName = "profile3.Relations2d.AddFix"
2000: profile3.Relations2d.AddFix(line6)
2001: stepName = "profile3.Dimensions.Constraint"
2002: profile3.Dimensions.Constraint = False
2003: stepName = "profile3.Dimensions.AddLength"
2004: dimension8 = profile3.Dimensions.AddLength(line4)
2005: stepName = "profile3.Dimensions.AddLength"
2006: dimension9 = profile3.Dimensions.AddLength(line5)
2007: stepName = "profile3.End"
2008: validation10 = profile3.[End](12)
2009: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2010: stepName = "profile3.Visible"
2011: profile3.Visible = False
2012: stepName = "helpers.BodyVolume"
2013: volume11 = BodyVolume(doc)
2014: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2015: array16 = TypedArray("Profile", New Object() {profile3})
2016: model = doc.Models.AddFiniteExtrudedProtrusion(1, array16, PlaneSide(plane1, 2, 2), 0.01)
2017: stepName = "helpers.CheckFeature"
2018: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2019: stepName = "model.ExtrudedProtrusions.Item"
2020: feature12 = model.ExtrudedProtrusions.Item(1)
2021: stepName = "helpers.EdgeAt"
2022: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2023: stepName = "helpers.VertexAt"
2024: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2025: stepName = "helpers.VertexAt"
2026: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2027: stepName = "helpers.BodyVolume"
2028: volume17 = BodyVolume(doc)
2029: stepName = "model.Rounds.AddVariable"
2030: array17 = TypedArray("Edge", New Object() {edge13})
2031: array18 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2032: array19 = TypedArray("Double", New Object() {0.001, 0.003})
2033: round16 = model.Rounds.AddVariable(1, array17, 2, array18, array19)
2034: stepName = "helpers.CheckFeature"
2035: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P04e"
2037: stepName = "helpers.BasePlane"
2038: plane1 = BasePlane(doc, "XY")
2039: stepName = "doc.ProfileSets.Add"
2040: ps2 = doc.ProfileSets.Add()
2041: stepName = "ps2.Profiles.Add"
2042: profile3 = ps2.Profiles.Add(plane1)
2043: stepName = "profile3.Lines2d.AddBy2Points"
2044: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2045: stepName = "profile3.Lines2d.AddBy2Points"
2046: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2047: stepName = "profile3.Lines2d.AddBy2Points"
2048: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2049: stepName = "profile3.Lines2d.AddBy2Points"
2050: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2051: stepName = "profile3.Relations2d.AddKeypoint"
2052: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2053: stepName = "profile3.Relations2d.AddKeypoint"
2054: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2055: stepName = "profile3.Relations2d.AddKeypoint"
2056: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2057: stepName = "profile3.Relations2d.AddKeypoint"
2058: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2059: stepName = "profile3.Relations2d.AddFix"
2060: profile3.Relations2d.AddFix(line4)
2061: stepName = "profile3.Relations2d.AddFix"
2062: profile3.Relations2d.AddFix(line6)
2063: stepName = "profile3.Dimensions.Constraint"
2064: profile3.Dimensions.Constraint = False
2065: stepName = "profile3.Dimensions.AddLength"
2066: dimension8 = profile3.Dimensions.AddLength(line4)
2067: stepName = "profile3.Dimensions.AddLength"
2068: dimension9 = profile3.Dimensions.AddLength(line5)
2069: stepName = "profile3.End"
2070: validation10 = profile3.[End](12)
2071: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2072: stepName = "profile3.Visible"
2073: profile3.Visible = False
2074: stepName = "helpers.BodyVolume"
2075: volume11 = BodyVolume(doc)
2076: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2077: array20 = TypedArray("Profile", New Object() {profile3})
2078: model = doc.Models.AddFiniteExtrudedProtrusion(1, array20, PlaneSide(plane1, 2, 2), 0.01)
2079: stepName = "helpers.CheckFeature"
2080: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2081: stepName = "model.ExtrudedProtrusions.Item"
2082: feature12 = model.ExtrudedProtrusions.Item(1)
2083: stepName = "helpers.EdgeAt"
2084: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
2085: stepName = "helpers.VertexAt"
2086: vertex14 = VertexAt(edge13, 0.01, 0.015, 0.0)
2087: stepName = "helpers.VertexAt"
2088: vertex15 = VertexAt(edge13, 0.01, 0.015, 0.01)
2089: stepName = "helpers.BodyVolume"
2090: volume17 = BodyVolume(doc)
2091: stepName = "model.Rounds.AddVariable"
2092: array21 = TypedArray("Edge", New Object() {edge13})
2093: array22 = TypedArray("Vertex", New Object() {vertex14, vertex15})
2094: array23 = TypedArray("Double", New Object() {0.003, 0.001})
2095: round16 = model.Rounds.AddVariable(1, array21, 2, array22, array23)
2096: stepName = "helpers.CheckFeature"
2097: CheckFeature(doc, round16, volume17, "change", "model.Rounds.AddVariable", False)
            Case "P05a"
2099: stepName = "helpers.BasePlane"
2100: plane1 = BasePlane(doc, "XY")
2101: stepName = "doc.ProfileSets.Add"
2102: ps2 = doc.ProfileSets.Add()
2103: stepName = "ps2.Profiles.Add"
2104: profile3 = ps2.Profiles.Add(plane1)
2105: stepName = "profile3.Lines2d.AddBy2Points"
2106: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2107: stepName = "profile3.Lines2d.AddBy2Points"
2108: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2109: stepName = "profile3.Lines2d.AddBy2Points"
2110: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2111: stepName = "profile3.Lines2d.AddBy2Points"
2112: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2113: stepName = "profile3.Relations2d.AddKeypoint"
2114: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2115: stepName = "profile3.Relations2d.AddKeypoint"
2116: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2117: stepName = "profile3.Relations2d.AddKeypoint"
2118: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2119: stepName = "profile3.Relations2d.AddKeypoint"
2120: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2121: stepName = "profile3.Relations2d.AddFix"
2122: profile3.Relations2d.AddFix(line4)
2123: stepName = "profile3.Relations2d.AddFix"
2124: profile3.Relations2d.AddFix(line6)
2125: stepName = "profile3.Dimensions.Constraint"
2126: profile3.Dimensions.Constraint = False
2127: stepName = "profile3.Dimensions.AddLength"
2128: dimension8 = profile3.Dimensions.AddLength(line4)
2129: stepName = "profile3.Dimensions.AddLength"
2130: dimension9 = profile3.Dimensions.AddLength(line5)
2131: stepName = "profile3.End"
2132: validation10 = profile3.[End](12)
2133: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2134: stepName = "profile3.Visible"
2135: profile3.Visible = False
2136: stepName = "helpers.BodyVolume"
2137: volume11 = BodyVolume(doc)
2138: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2139: array24 = TypedArray("Profile", New Object() {profile3})
2140: model = doc.Models.AddFiniteExtrudedProtrusion(1, array24, PlaneSide(plane1, 2, 2), 0.01)
2141: stepName = "helpers.CheckFeature"
2142: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2143: stepName = "model.ExtrudedProtrusions.Item"
2144: feature12 = model.ExtrudedProtrusions.Item(1)
2145: stepName = "helpers.EdgeAt"
2146: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2147: stepName = "helpers.BodyVolume"
2148: volume15 = BodyVolume(doc)
2149: stepName = "model.Chamfers.AddEqualSetback"
2150: array25 = TypedArray("Edge", New Object() {edge13})
2151: chamfer14 = model.Chamfers.AddEqualSetback(1, array25, 0.001)
2152: stepName = "helpers.CheckFeature"
2153: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05b"
2155: stepName = "helpers.BasePlane"
2156: plane1 = BasePlane(doc, "XY")
2157: stepName = "doc.ProfileSets.Add"
2158: ps2 = doc.ProfileSets.Add()
2159: stepName = "ps2.Profiles.Add"
2160: profile3 = ps2.Profiles.Add(plane1)
2161: stepName = "profile3.Lines2d.AddBy2Points"
2162: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2163: stepName = "profile3.Lines2d.AddBy2Points"
2164: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2165: stepName = "profile3.Lines2d.AddBy2Points"
2166: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2167: stepName = "profile3.Lines2d.AddBy2Points"
2168: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2169: stepName = "profile3.Relations2d.AddKeypoint"
2170: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2171: stepName = "profile3.Relations2d.AddKeypoint"
2172: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2173: stepName = "profile3.Relations2d.AddKeypoint"
2174: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2175: stepName = "profile3.Relations2d.AddKeypoint"
2176: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2177: stepName = "profile3.Relations2d.AddFix"
2178: profile3.Relations2d.AddFix(line4)
2179: stepName = "profile3.Relations2d.AddFix"
2180: profile3.Relations2d.AddFix(line6)
2181: stepName = "profile3.Dimensions.Constraint"
2182: profile3.Dimensions.Constraint = False
2183: stepName = "profile3.Dimensions.AddLength"
2184: dimension8 = profile3.Dimensions.AddLength(line4)
2185: stepName = "profile3.Dimensions.AddLength"
2186: dimension9 = profile3.Dimensions.AddLength(line5)
2187: stepName = "profile3.End"
2188: validation10 = profile3.[End](12)
2189: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2190: stepName = "profile3.Visible"
2191: profile3.Visible = False
2192: stepName = "helpers.BodyVolume"
2193: volume11 = BodyVolume(doc)
2194: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2195: array26 = TypedArray("Profile", New Object() {profile3})
2196: model = doc.Models.AddFiniteExtrudedProtrusion(1, array26, PlaneSide(plane1, 2, 2), 0.01)
2197: stepName = "helpers.CheckFeature"
2198: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2199: stepName = "model.ExtrudedProtrusions.Item"
2200: feature12 = model.ExtrudedProtrusions.Item(1)
2201: stepName = "helpers.EdgeAt"
2202: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2203: stepName = "helpers.BodyVolume"
2204: volume15 = BodyVolume(doc)
2205: stepName = "model.Chamfers.AddEqualSetback"
2206: array27 = TypedArray("Edge", New Object() {edge13})
2207: chamfer14 = model.Chamfers.AddEqualSetback(1, array27, 0.0015)
2208: stepName = "helpers.CheckFeature"
2209: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
            Case "P05c"
2211: stepName = "helpers.BasePlane"
2212: plane1 = BasePlane(doc, "XY")
2213: stepName = "doc.ProfileSets.Add"
2214: ps2 = doc.ProfileSets.Add()
2215: stepName = "ps2.Profiles.Add"
2216: profile3 = ps2.Profiles.Add(plane1)
2217: stepName = "profile3.Lines2d.AddBy2Points"
2218: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2219: stepName = "profile3.Lines2d.AddBy2Points"
2220: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2221: stepName = "profile3.Lines2d.AddBy2Points"
2222: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2223: stepName = "profile3.Lines2d.AddBy2Points"
2224: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2225: stepName = "profile3.Relations2d.AddKeypoint"
2226: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2227: stepName = "profile3.Relations2d.AddKeypoint"
2228: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2229: stepName = "profile3.Relations2d.AddKeypoint"
2230: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2231: stepName = "profile3.Relations2d.AddKeypoint"
2232: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2233: stepName = "profile3.Relations2d.AddFix"
2234: profile3.Relations2d.AddFix(line4)
2235: stepName = "profile3.Relations2d.AddFix"
2236: profile3.Relations2d.AddFix(line6)
2237: stepName = "profile3.Dimensions.Constraint"
2238: profile3.Dimensions.Constraint = False
2239: stepName = "profile3.Dimensions.AddLength"
2240: dimension8 = profile3.Dimensions.AddLength(line4)
2241: stepName = "profile3.Dimensions.AddLength"
2242: dimension9 = profile3.Dimensions.AddLength(line5)
2243: stepName = "profile3.End"
2244: validation10 = profile3.[End](12)
2245: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2246: stepName = "profile3.Visible"
2247: profile3.Visible = False
2248: stepName = "helpers.BodyVolume"
2249: volume11 = BodyVolume(doc)
2250: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2251: array28 = TypedArray("Profile", New Object() {profile3})
2252: model = doc.Models.AddFiniteExtrudedProtrusion(1, array28, PlaneSide(plane1, 2, 2), 0.01)
2253: stepName = "helpers.CheckFeature"
2254: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2255: stepName = "model.ExtrudedProtrusions.Item"
2256: feature12 = model.ExtrudedProtrusions.Item(1)
2257: stepName = "helpers.EdgeAt"
2258: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2259: stepName = "helpers.ChamferFace"
2260: face14 = ChamferFace(model, edge13, False)
2261: stepName = "helpers.BodyVolume"
2262: volume16 = BodyVolume(doc)
2263: stepName = "model.Chamfers.AddUnequalSetback"
2264: array29 = TypedArray("Edge", New Object() {edge13})
2265: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array29, 0.001, 0.002)
2266: stepName = "helpers.CheckFeature"
2267: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05d"
2269: stepName = "helpers.BasePlane"
2270: plane1 = BasePlane(doc, "XY")
2271: stepName = "doc.ProfileSets.Add"
2272: ps2 = doc.ProfileSets.Add()
2273: stepName = "ps2.Profiles.Add"
2274: profile3 = ps2.Profiles.Add(plane1)
2275: stepName = "profile3.Lines2d.AddBy2Points"
2276: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2277: stepName = "profile3.Lines2d.AddBy2Points"
2278: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2279: stepName = "profile3.Lines2d.AddBy2Points"
2280: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2281: stepName = "profile3.Lines2d.AddBy2Points"
2282: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2283: stepName = "profile3.Relations2d.AddKeypoint"
2284: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2285: stepName = "profile3.Relations2d.AddKeypoint"
2286: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2287: stepName = "profile3.Relations2d.AddKeypoint"
2288: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2289: stepName = "profile3.Relations2d.AddKeypoint"
2290: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2291: stepName = "profile3.Relations2d.AddFix"
2292: profile3.Relations2d.AddFix(line4)
2293: stepName = "profile3.Relations2d.AddFix"
2294: profile3.Relations2d.AddFix(line6)
2295: stepName = "profile3.Dimensions.Constraint"
2296: profile3.Dimensions.Constraint = False
2297: stepName = "profile3.Dimensions.AddLength"
2298: dimension8 = profile3.Dimensions.AddLength(line4)
2299: stepName = "profile3.Dimensions.AddLength"
2300: dimension9 = profile3.Dimensions.AddLength(line5)
2301: stepName = "profile3.End"
2302: validation10 = profile3.[End](12)
2303: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2304: stepName = "profile3.Visible"
2305: profile3.Visible = False
2306: stepName = "helpers.BodyVolume"
2307: volume11 = BodyVolume(doc)
2308: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2309: array30 = TypedArray("Profile", New Object() {profile3})
2310: model = doc.Models.AddFiniteExtrudedProtrusion(1, array30, PlaneSide(plane1, 2, 2), 0.01)
2311: stepName = "helpers.CheckFeature"
2312: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2313: stepName = "model.ExtrudedProtrusions.Item"
2314: feature12 = model.ExtrudedProtrusions.Item(1)
2315: stepName = "helpers.EdgeAt"
2316: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2317: stepName = "helpers.ChamferFace"
2318: face14 = ChamferFace(model, edge13, True)
2319: stepName = "helpers.BodyVolume"
2320: volume16 = BodyVolume(doc)
2321: stepName = "model.Chamfers.AddUnequalSetback"
2322: array31 = TypedArray("Edge", New Object() {edge13})
2323: chamfer15 = model.Chamfers.AddUnequalSetback(face14, 1, array31, 0.001, 0.002)
2324: stepName = "helpers.CheckFeature"
2325: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddUnequalSetback", False)
            Case "P05e"
2327: stepName = "helpers.BasePlane"
2328: plane1 = BasePlane(doc, "XY")
2329: stepName = "doc.ProfileSets.Add"
2330: ps2 = doc.ProfileSets.Add()
2331: stepName = "ps2.Profiles.Add"
2332: profile3 = ps2.Profiles.Add(plane1)
2333: stepName = "profile3.Lines2d.AddBy2Points"
2334: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2335: stepName = "profile3.Lines2d.AddBy2Points"
2336: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2337: stepName = "profile3.Lines2d.AddBy2Points"
2338: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2339: stepName = "profile3.Lines2d.AddBy2Points"
2340: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2341: stepName = "profile3.Relations2d.AddKeypoint"
2342: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2343: stepName = "profile3.Relations2d.AddKeypoint"
2344: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2345: stepName = "profile3.Relations2d.AddKeypoint"
2346: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2347: stepName = "profile3.Relations2d.AddKeypoint"
2348: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2349: stepName = "profile3.Relations2d.AddFix"
2350: profile3.Relations2d.AddFix(line4)
2351: stepName = "profile3.Relations2d.AddFix"
2352: profile3.Relations2d.AddFix(line6)
2353: stepName = "profile3.Dimensions.Constraint"
2354: profile3.Dimensions.Constraint = False
2355: stepName = "profile3.Dimensions.AddLength"
2356: dimension8 = profile3.Dimensions.AddLength(line4)
2357: stepName = "profile3.Dimensions.AddLength"
2358: dimension9 = profile3.Dimensions.AddLength(line5)
2359: stepName = "profile3.End"
2360: validation10 = profile3.[End](12)
2361: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2362: stepName = "profile3.Visible"
2363: profile3.Visible = False
2364: stepName = "helpers.BodyVolume"
2365: volume11 = BodyVolume(doc)
2366: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2367: array32 = TypedArray("Profile", New Object() {profile3})
2368: model = doc.Models.AddFiniteExtrudedProtrusion(1, array32, PlaneSide(plane1, 2, 2), 0.01)
2369: stepName = "helpers.CheckFeature"
2370: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2371: stepName = "model.ExtrudedProtrusions.Item"
2372: feature12 = model.ExtrudedProtrusions.Item(1)
2373: stepName = "helpers.EdgeAt"
2374: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2375: stepName = "helpers.FaceAt"
2376: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2377: stepName = "helpers.BodyVolume"
2378: volume16 = BodyVolume(doc)
2379: stepName = "model.Chamfers.AddSetbackAngle"
2380: array33 = TypedArray("Edge", New Object() {edge13})
2381: chamfer15 = model.Chamfers.AddSetbackAngle(face14, 1, array33, 0.002, 0.5235987755982988)
2382: stepName = "helpers.CheckFeature"
2383: CheckFeature(doc, chamfer15, volume16, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P05f"
2385: stepName = "helpers.BasePlane"
2386: plane1 = BasePlane(doc, "XY")
2387: stepName = "doc.ProfileSets.Add"
2388: ps2 = doc.ProfileSets.Add()
2389: stepName = "ps2.Profiles.Add"
2390: profile3 = ps2.Profiles.Add(plane1)
2391: stepName = "profile3.Lines2d.AddBy2Points"
2392: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2393: stepName = "profile3.Lines2d.AddBy2Points"
2394: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2395: stepName = "profile3.Lines2d.AddBy2Points"
2396: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2397: stepName = "profile3.Lines2d.AddBy2Points"
2398: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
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
2418: validation10 = profile3.[End](12)
2419: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2420: stepName = "profile3.Visible"
2421: profile3.Visible = False
2422: stepName = "helpers.BodyVolume"
2423: volume11 = BodyVolume(doc)
2424: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2425: array34 = TypedArray("Profile", New Object() {profile3})
2426: model = doc.Models.AddFiniteExtrudedProtrusion(1, array34, PlaneSide(plane1, 2, 2), 0.01)
2427: stepName = "helpers.CheckFeature"
2428: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2429: stepName = "model.ExtrudedProtrusions.Item"
2430: feature12 = model.ExtrudedProtrusions.Item(1)
2431: stepName = "helpers.EdgeAt"
2432: edge13 = EdgeAt(model, 0.0, 0.015, 0.01, 0)
2433: stepName = "helpers.FaceAt"
2434: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2435: stepName = "helpers.OtherFace"
2436: face15 = OtherFace(model, edge13, face14)
2437: stepName = "helpers.BodyVolume"
2438: volume17 = BodyVolume(doc)
2439: stepName = "model.Chamfers.AddSetbackAngle"
2440: array35 = TypedArray("Edge", New Object() {edge13})
2441: chamfer16 = model.Chamfers.AddSetbackAngle(face15, 1, array35, 0.002, 0.5235987755982988)
2442: stepName = "helpers.CheckFeature"
2443: CheckFeature(doc, chamfer16, volume17, "change", "model.Chamfers.AddSetbackAngle", False)
            Case "P06a"
2445: stepName = "helpers.BasePlane"
2446: plane1 = BasePlane(doc, "XY")
2447: stepName = "doc.ProfileSets.Add"
2448: ps2 = doc.ProfileSets.Add()
2449: stepName = "ps2.Profiles.Add"
2450: profile3 = ps2.Profiles.Add(plane1)
2451: stepName = "profile3.Lines2d.AddBy2Points"
2452: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2453: stepName = "profile3.Lines2d.AddBy2Points"
2454: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2455: stepName = "profile3.Lines2d.AddBy2Points"
2456: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2457: stepName = "profile3.Lines2d.AddBy2Points"
2458: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2459: stepName = "profile3.Relations2d.AddKeypoint"
2460: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2461: stepName = "profile3.Relations2d.AddKeypoint"
2462: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2463: stepName = "profile3.Relations2d.AddKeypoint"
2464: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2465: stepName = "profile3.Relations2d.AddKeypoint"
2466: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2467: stepName = "profile3.Relations2d.AddFix"
2468: profile3.Relations2d.AddFix(line4)
2469: stepName = "profile3.Relations2d.AddFix"
2470: profile3.Relations2d.AddFix(line6)
2471: stepName = "profile3.Dimensions.Constraint"
2472: profile3.Dimensions.Constraint = False
2473: stepName = "profile3.Dimensions.AddLength"
2474: dimension8 = profile3.Dimensions.AddLength(line4)
2475: stepName = "profile3.Dimensions.AddLength"
2476: dimension9 = profile3.Dimensions.AddLength(line5)
2477: stepName = "profile3.End"
2478: validation10 = profile3.[End](12)
2479: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2480: stepName = "profile3.Visible"
2481: profile3.Visible = False
2482: stepName = "helpers.BodyVolume"
2483: volume11 = BodyVolume(doc)
2484: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2485: array36 = TypedArray("Profile", New Object() {profile3})
2486: model = doc.Models.AddFiniteExtrudedProtrusion(1, array36, PlaneSide(plane1, 2, 2), 0.01)
2487: stepName = "helpers.CheckFeature"
2488: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2489: stepName = "model.ExtrudedProtrusions.Item"
2490: feature12 = model.ExtrudedProtrusions.Item(1)
2491: stepName = "helpers.FaceAt"
2492: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2493: stepName = "helpers.BodyVolume"
2494: volume15 = BodyVolume(doc)
2495: stepName = "model.Thinwalls.Add"
2496: array37 = TypedArray("Face", New Object() {face14})
2497: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.0015, array37)
2498: stepName = "helpers.CheckFeature"
2499: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P06b"
2501: stepName = "helpers.BasePlane"
2502: plane1 = BasePlane(doc, "XY")
2503: stepName = "doc.ProfileSets.Add"
2504: ps2 = doc.ProfileSets.Add()
2505: stepName = "ps2.Profiles.Add"
2506: profile3 = ps2.Profiles.Add(plane1)
2507: stepName = "profile3.Lines2d.AddBy2Points"
2508: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2509: stepName = "profile3.Lines2d.AddBy2Points"
2510: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2511: stepName = "profile3.Lines2d.AddBy2Points"
2512: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2513: stepName = "profile3.Lines2d.AddBy2Points"
2514: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2515: stepName = "profile3.Relations2d.AddKeypoint"
2516: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2517: stepName = "profile3.Relations2d.AddKeypoint"
2518: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2519: stepName = "profile3.Relations2d.AddKeypoint"
2520: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2521: stepName = "profile3.Relations2d.AddKeypoint"
2522: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2523: stepName = "profile3.Relations2d.AddFix"
2524: profile3.Relations2d.AddFix(line4)
2525: stepName = "profile3.Relations2d.AddFix"
2526: profile3.Relations2d.AddFix(line6)
2527: stepName = "profile3.Dimensions.Constraint"
2528: profile3.Dimensions.Constraint = False
2529: stepName = "profile3.Dimensions.AddLength"
2530: dimension8 = profile3.Dimensions.AddLength(line4)
2531: stepName = "profile3.Dimensions.AddLength"
2532: dimension9 = profile3.Dimensions.AddLength(line5)
2533: stepName = "profile3.End"
2534: validation10 = profile3.[End](12)
2535: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2536: stepName = "profile3.Visible"
2537: profile3.Visible = False
2538: stepName = "helpers.BodyVolume"
2539: volume11 = BodyVolume(doc)
2540: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2541: array38 = TypedArray("Profile", New Object() {profile3})
2542: model = doc.Models.AddFiniteExtrudedProtrusion(1, array38, PlaneSide(plane1, 2, 2), 0.01)
2543: stepName = "helpers.CheckFeature"
2544: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2545: stepName = "model.ExtrudedProtrusions.Item"
2546: feature12 = model.ExtrudedProtrusions.Item(1)
2547: stepName = "helpers.FaceAt"
2548: face14 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
2549: stepName = "helpers.BodyVolume"
2550: volume15 = BodyVolume(doc)
2551: stepName = "model.Thinwalls.Add"
2552: array39 = TypedArray("Face", New Object() {face14})
2553: thinwall13 = model.Thinwalls.Add(ApiConstant("FeaturePropertyConstants", "igInside"), 0.002, array39)
2554: stepName = "helpers.CheckFeature"
2555: CheckFeature(doc, thinwall13, volume15, "change", "model.Thinwalls.Add", False)
            Case "P07a"
2557: stepName = "helpers.BasePlane"
2558: plane1 = BasePlane(doc, "XY")
2559: stepName = "doc.ProfileSets.Add"
2560: ps2 = doc.ProfileSets.Add()
2561: stepName = "ps2.Profiles.Add"
2562: profile3 = ps2.Profiles.Add(plane1)
2563: stepName = "profile3.Lines2d.AddBy2Points"
2564: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2565: stepName = "profile3.Lines2d.AddBy2Points"
2566: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2567: stepName = "profile3.Lines2d.AddBy2Points"
2568: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2569: stepName = "profile3.Lines2d.AddBy2Points"
2570: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2571: stepName = "profile3.Relations2d.AddKeypoint"
2572: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2573: stepName = "profile3.Relations2d.AddKeypoint"
2574: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2575: stepName = "profile3.Relations2d.AddKeypoint"
2576: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2577: stepName = "profile3.Relations2d.AddKeypoint"
2578: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2579: stepName = "profile3.Relations2d.AddFix"
2580: profile3.Relations2d.AddFix(line4)
2581: stepName = "profile3.Relations2d.AddFix"
2582: profile3.Relations2d.AddFix(line6)
2583: stepName = "profile3.Dimensions.Constraint"
2584: profile3.Dimensions.Constraint = False
2585: stepName = "profile3.Dimensions.AddLength"
2586: dimension8 = profile3.Dimensions.AddLength(line4)
2587: stepName = "profile3.Dimensions.AddLength"
2588: dimension9 = profile3.Dimensions.AddLength(line5)
2589: stepName = "profile3.End"
2590: validation10 = profile3.[End](12)
2591: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2592: stepName = "profile3.Visible"
2593: profile3.Visible = False
2594: stepName = "helpers.BodyVolume"
2595: volume11 = BodyVolume(doc)
2596: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2597: array40 = TypedArray("Profile", New Object() {profile3})
2598: model = doc.Models.AddFiniteExtrudedProtrusion(1, array40, PlaneSide(plane1, 2, 2), 0.005)
2599: stepName = "helpers.CheckFeature"
2600: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2601: stepName = "model.ExtrudedProtrusions.Item"
2602: feature12 = model.ExtrudedProtrusions.Item(1)
2603: stepName = "helpers.FaceAt"
2604: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2605: stepName = "doc.RefPlanes.AddParallelByDistance"
2606: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2607: stepName = "doc.ProfileSets.Add"
2608: ps15 = doc.ProfileSets.Add()
2609: stepName = "ps15.Profiles.Add"
2610: profile16 = ps15.Profiles.Add(plane14)
2611: stepName = "profile16.Holes2d.Add"
2612: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2613: stepName = "profile16.End"
2614: validation18 = profile16.[End](1)
2615: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2616: stepName = "profile16.Visible"
2617: profile16.Visible = False
2618: stepName = "doc.HoleDataCollection.Add"
2619: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2620: stepName = "helpers.BodyVolume"
2621: volume21 = BodyVolume(doc)
2622: stepName = "model.Holes.AddThroughAll"
2623: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2624: stepName = "helpers.CheckFeature"
2625: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2626: stepName = "helpers.BasePlane"
2627: plane22 = BasePlane(doc, "XY")
2628: stepName = "helpers.BodyVolume"
2629: volume24 = BodyVolume(doc)
2630: stepName = "model.Patterns.AddByRectangular"
2631: array41 = TypedArray("Hole", New Object() {hole20})
2632: pattern23 = model.Patterns.AddByRectangular(1, array41, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2633: stepName = "helpers.CheckFeature"
2634: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P07b"
2636: stepName = "helpers.BasePlane"
2637: plane1 = BasePlane(doc, "XY")
2638: stepName = "doc.ProfileSets.Add"
2639: ps2 = doc.ProfileSets.Add()
2640: stepName = "ps2.Profiles.Add"
2641: profile3 = ps2.Profiles.Add(plane1)
2642: stepName = "profile3.Lines2d.AddBy2Points"
2643: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
2644: stepName = "profile3.Lines2d.AddBy2Points"
2645: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1))
2646: stepName = "profile3.Lines2d.AddBy2Points"
2647: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.04, 0.0, 0), Coordinate(profile3, 0.06, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
2648: stepName = "profile3.Lines2d.AddBy2Points"
2649: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
2650: stepName = "profile3.Relations2d.AddKeypoint"
2651: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2652: stepName = "profile3.Relations2d.AddKeypoint"
2653: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2654: stepName = "profile3.Relations2d.AddKeypoint"
2655: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2656: stepName = "profile3.Relations2d.AddKeypoint"
2657: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2658: stepName = "profile3.Relations2d.AddFix"
2659: profile3.Relations2d.AddFix(line4)
2660: stepName = "profile3.Relations2d.AddFix"
2661: profile3.Relations2d.AddFix(line6)
2662: stepName = "profile3.Dimensions.Constraint"
2663: profile3.Dimensions.Constraint = False
2664: stepName = "profile3.Dimensions.AddLength"
2665: dimension8 = profile3.Dimensions.AddLength(line4)
2666: stepName = "profile3.Dimensions.AddLength"
2667: dimension9 = profile3.Dimensions.AddLength(line5)
2668: stepName = "profile3.End"
2669: validation10 = profile3.[End](12)
2670: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2671: stepName = "profile3.Visible"
2672: profile3.Visible = False
2673: stepName = "helpers.BodyVolume"
2674: volume11 = BodyVolume(doc)
2675: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2676: array42 = TypedArray("Profile", New Object() {profile3})
2677: model = doc.Models.AddFiniteExtrudedProtrusion(1, array42, PlaneSide(plane1, 2, 2), 0.005)
2678: stepName = "helpers.CheckFeature"
2679: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2680: stepName = "model.ExtrudedProtrusions.Item"
2681: feature12 = model.ExtrudedProtrusions.Item(1)
2682: stepName = "helpers.FaceAt"
2683: face13 = FaceAt(model, 0.005, 0.005, 0.005, 0, 0, 1)
2684: stepName = "doc.RefPlanes.AddParallelByDistance"
2685: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2686: stepName = "doc.ProfileSets.Add"
2687: ps15 = doc.ProfileSets.Add()
2688: stepName = "ps15.Profiles.Add"
2689: profile16 = ps15.Profiles.Add(plane14)
2690: stepName = "profile16.Holes2d.Add"
2691: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.005, 0.005, 0.005, 0), Coordinate(profile16, 0.005, 0.005, 0.005, 1))
2692: stepName = "profile16.End"
2693: validation18 = profile16.[End](1)
2694: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
2695: stepName = "profile16.Visible"
2696: profile16.Visible = False
2697: stepName = "doc.HoleDataCollection.Add"
2698: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
2699: stepName = "helpers.BodyVolume"
2700: volume21 = BodyVolume(doc)
2701: stepName = "model.Holes.AddThroughAll"
2702: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
2703: stepName = "helpers.CheckFeature"
2704: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
2705: stepName = "helpers.BasePlane"
2706: plane22 = BasePlane(doc, "XY")
2707: stepName = "helpers.BodyVolume"
2708: volume24 = BodyVolume(doc)
2709: stepName = "model.Patterns.AddByRectangular"
2710: array43 = TypedArray("Hole", New Object() {hole20})
2711: pattern23 = model.Patterns.AddByRectangular(1, array43, plane22, 4, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
2712: stepName = "helpers.CheckFeature"
2713: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "P08a"
2715: stepName = "helpers.BasePlane"
2716: plane1 = BasePlane(doc, "XY")
2717: stepName = "doc.ProfileSets.Add"
2718: ps2 = doc.ProfileSets.Add()
2719: stepName = "ps2.Profiles.Add"
2720: profile3 = ps2.Profiles.Add(plane1)
2721: stepName = "profile3.Circles2d.AddByCenterRadius"
2722: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2723: stepName = "profile3.Relations2d.AddFix"
2724: profile3.Relations2d.AddFix(circle4)
2725: stepName = "profile3.Dimensions.Constraint"
2726: profile3.Dimensions.Constraint = False
2727: stepName = "profile3.Dimensions.AddCircularDiameter"
2728: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2729: stepName = "profile3.End"
2730: validation6 = profile3.[End](12)
2731: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2732: stepName = "profile3.Visible"
2733: profile3.Visible = False
2734: stepName = "helpers.BodyVolume"
2735: volume7 = BodyVolume(doc)
2736: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2737: array44 = TypedArray("Profile", New Object() {profile3})
2738: model = doc.Models.AddFiniteExtrudedProtrusion(1, array44, PlaneSide(plane1, 2, 2), 0.005)
2739: stepName = "helpers.CheckFeature"
2740: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2741: stepName = "model.ExtrudedProtrusions.Item"
2742: feature8 = model.ExtrudedProtrusions.Item(1)
2743: stepName = "helpers.FaceAt"
2744: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2745: stepName = "doc.RefPlanes.AddParallelByDistance"
2746: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2747: stepName = "doc.ProfileSets.Add"
2748: ps11 = doc.ProfileSets.Add()
2749: stepName = "ps11.Profiles.Add"
2750: profile12 = ps11.Profiles.Add(plane10)
2751: stepName = "profile12.Holes2d.Add"
2752: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2753: stepName = "profile12.End"
2754: validation14 = profile12.[End](1)
2755: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2756: stepName = "profile12.Visible"
2757: profile12.Visible = False
2758: stepName = "doc.HoleDataCollection.Add"
2759: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2760: stepName = "helpers.BodyVolume"
2761: volume17 = BodyVolume(doc)
2762: stepName = "model.Holes.AddThroughAll"
2763: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2764: stepName = "helpers.CheckFeature"
2765: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2766: stepName = "helpers.BasePlane"
2767: plane18 = BasePlane(doc, "XY")
2768: stepName = "helpers.BodyVolume"
2769: volume20 = BodyVolume(doc)
2770: stepName = "model.Patterns.AddByCircular"
2771: array45 = TypedArray("Hole", New Object() {hole16})
2772: array46 = TypedArray("Double", New Object() {0, 0, 0})
2773: pattern19 = model.Patterns.AddByCircular(1, array45, plane18, 6, 1.0471975511965976, array46, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2774: stepName = "helpers.CheckFeature"
2775: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P08b"
2777: stepName = "helpers.BasePlane"
2778: plane1 = BasePlane(doc, "XY")
2779: stepName = "doc.ProfileSets.Add"
2780: ps2 = doc.ProfileSets.Add()
2781: stepName = "ps2.Profiles.Add"
2782: profile3 = ps2.Profiles.Add(plane1)
2783: stepName = "profile3.Circles2d.AddByCenterRadius"
2784: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.03)
2785: stepName = "profile3.Relations2d.AddFix"
2786: profile3.Relations2d.AddFix(circle4)
2787: stepName = "profile3.Dimensions.Constraint"
2788: profile3.Dimensions.Constraint = False
2789: stepName = "profile3.Dimensions.AddCircularDiameter"
2790: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
2791: stepName = "profile3.End"
2792: validation6 = profile3.[End](12)
2793: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
2794: stepName = "profile3.Visible"
2795: profile3.Visible = False
2796: stepName = "helpers.BodyVolume"
2797: volume7 = BodyVolume(doc)
2798: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2799: array47 = TypedArray("Profile", New Object() {profile3})
2800: model = doc.Models.AddFiniteExtrudedProtrusion(1, array47, PlaneSide(plane1, 2, 2), 0.005)
2801: stepName = "helpers.CheckFeature"
2802: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2803: stepName = "model.ExtrudedProtrusions.Item"
2804: feature8 = model.ExtrudedProtrusions.Item(1)
2805: stepName = "helpers.FaceAt"
2806: face9 = FaceAt(model, 0.02, 0.0, 0.005, 0, 0, 1)
2807: stepName = "doc.RefPlanes.AddParallelByDistance"
2808: plane10 = doc.RefPlanes.AddParallelByDistance(face9, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2809: stepName = "doc.ProfileSets.Add"
2810: ps11 = doc.ProfileSets.Add()
2811: stepName = "ps11.Profiles.Add"
2812: profile12 = ps11.Profiles.Add(plane10)
2813: stepName = "profile12.Holes2d.Add"
2814: point13 = profile12.Holes2d.Add(Coordinate(profile12, 0.02, 0.0, 0.005, 0), Coordinate(profile12, 0.02, 0.0, 0.005, 1))
2815: stepName = "profile12.End"
2816: validation14 = profile12.[End](1)
2817: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
2818: stepName = "profile12.Visible"
2819: profile12.Visible = False
2820: stepName = "doc.HoleDataCollection.Add"
2821: holedata15 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
2822: stepName = "helpers.BodyVolume"
2823: volume17 = BodyVolume(doc)
2824: stepName = "model.Holes.AddThroughAll"
2825: hole16 = model.Holes.AddThroughAll(profile12, 1, holedata15)
2826: stepName = "helpers.CheckFeature"
2827: CheckFeature(doc, hole16, volume17, "change", "model.Holes.AddThroughAll", False)
2828: stepName = "helpers.BasePlane"
2829: plane18 = BasePlane(doc, "XY")
2830: stepName = "helpers.BodyVolume"
2831: volume20 = BodyVolume(doc)
2832: stepName = "model.Patterns.AddByCircular"
2833: array48 = TypedArray("Hole", New Object() {hole16})
2834: array49 = TypedArray("Double", New Object() {0, 0, 0})
2835: pattern19 = model.Patterns.AddByCircular(1, array48, plane18, 8, 0.7853981633974483, array49, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), ApiConstant("PatternCurveAnchorSideConstants", "sePatternCurveLeftSide"), False)
2836: stepName = "helpers.CheckFeature"
2837: CheckFeature(doc, pattern19, volume20, "change", "model.Patterns.AddByCircular", False)
            Case "P09a"
2839: stepName = "helpers.BasePlane"
2840: plane1 = BasePlane(doc, "XY")
2841: stepName = "doc.ProfileSets.Add"
2842: ps2 = doc.ProfileSets.Add()
2843: stepName = "ps2.Profiles.Add"
2844: profile3 = ps2.Profiles.Add(plane1)
2845: stepName = "profile3.Lines2d.AddBy2Points"
2846: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2847: stepName = "profile3.Lines2d.AddBy2Points"
2848: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2849: stepName = "profile3.Lines2d.AddBy2Points"
2850: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2851: stepName = "profile3.Lines2d.AddBy2Points"
2852: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2853: stepName = "profile3.Relations2d.AddKeypoint"
2854: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2855: stepName = "profile3.Relations2d.AddKeypoint"
2856: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2857: stepName = "profile3.Relations2d.AddKeypoint"
2858: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2859: stepName = "profile3.Relations2d.AddKeypoint"
2860: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2861: stepName = "profile3.Relations2d.AddFix"
2862: profile3.Relations2d.AddFix(line4)
2863: stepName = "profile3.Relations2d.AddFix"
2864: profile3.Relations2d.AddFix(line6)
2865: stepName = "profile3.Dimensions.Constraint"
2866: profile3.Dimensions.Constraint = False
2867: stepName = "profile3.Dimensions.AddLength"
2868: dimension8 = profile3.Dimensions.AddLength(line4)
2869: stepName = "profile3.Dimensions.AddLength"
2870: dimension9 = profile3.Dimensions.AddLength(line5)
2871: stepName = "profile3.End"
2872: validation10 = profile3.[End](12)
2873: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2874: stepName = "profile3.Visible"
2875: profile3.Visible = False
2876: stepName = "helpers.BodyVolume"
2877: volume11 = BodyVolume(doc)
2878: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2879: array50 = TypedArray("Profile", New Object() {profile3})
2880: model = doc.Models.AddFiniteExtrudedProtrusion(1, array50, PlaneSide(plane1, 2, 2), 0.01)
2881: stepName = "helpers.CheckFeature"
2882: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2883: stepName = "model.ExtrudedProtrusions.Item"
2884: feature12 = model.ExtrudedProtrusions.Item(1)
2885: stepName = "helpers.FaceAt"
2886: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2887: stepName = "doc.RefPlanes.AddParallelByDistance"
2888: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2889: stepName = "doc.ProfileSets.Add"
2890: ps15 = doc.ProfileSets.Add()
2891: stepName = "ps15.Profiles.Add"
2892: profile16 = ps15.Profiles.Add(plane14)
2893: stepName = "profile16.Lines2d.AddBy2Points"
2894: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
2895: stepName = "profile16.Lines2d.AddBy2Points"
2896: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
2897: stepName = "profile16.Lines2d.AddBy2Points"
2898: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
2899: stepName = "profile16.Lines2d.AddBy2Points"
2900: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
2901: stepName = "profile16.Relations2d.AddKeypoint"
2902: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
2903: stepName = "profile16.Relations2d.AddKeypoint"
2904: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
2905: stepName = "profile16.Relations2d.AddKeypoint"
2906: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
2907: stepName = "profile16.Relations2d.AddKeypoint"
2908: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
2909: stepName = "profile16.Relations2d.AddFix"
2910: profile16.Relations2d.AddFix(line17)
2911: stepName = "profile16.Relations2d.AddFix"
2912: profile16.Relations2d.AddFix(line19)
2913: stepName = "profile16.Dimensions.Constraint"
2914: profile16.Dimensions.Constraint = False
2915: stepName = "profile16.Dimensions.AddLength"
2916: dimension21 = profile16.Dimensions.AddLength(line17)
2917: stepName = "profile16.Dimensions.AddLength"
2918: dimension22 = profile16.Dimensions.AddLength(line18)
2919: stepName = "profile16.End"
2920: validation23 = profile16.[End](1)
2921: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
2922: stepName = "profile16.Visible"
2923: profile16.Visible = False
2924: stepName = "helpers.BodyVolume"
2925: volume25 = BodyVolume(doc)
2926: stepName = "model.ExtrudedProtrusions.AddFinite"
2927: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
2928: stepName = "helpers.CheckFeature"
2929: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
2930: stepName = "helpers.BasePlane"
2931: plane26 = BasePlane(doc, "XZ")
2932: stepName = "helpers.BodyVolume"
2933: volume28 = BodyVolume(doc)
2934: stepName = "model.MirrorCopies.Add"
2935: array51 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
2936: mirror27 = model.MirrorCopies.Add(plane26, 1, array51)
2937: stepName = "helpers.CheckFeature"
2938: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P09b"
2940: stepName = "helpers.BasePlane"
2941: plane1 = BasePlane(doc, "XY")
2942: stepName = "doc.ProfileSets.Add"
2943: ps2 = doc.ProfileSets.Add()
2944: stepName = "ps2.Profiles.Add"
2945: profile3 = ps2.Profiles.Add(plane1)
2946: stepName = "profile3.Lines2d.AddBy2Points"
2947: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
2948: stepName = "profile3.Lines2d.AddBy2Points"
2949: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
2950: stepName = "profile3.Lines2d.AddBy2Points"
2951: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
2952: stepName = "profile3.Lines2d.AddBy2Points"
2953: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
2954: stepName = "profile3.Relations2d.AddKeypoint"
2955: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
2956: stepName = "profile3.Relations2d.AddKeypoint"
2957: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
2958: stepName = "profile3.Relations2d.AddKeypoint"
2959: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
2960: stepName = "profile3.Relations2d.AddKeypoint"
2961: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
2962: stepName = "profile3.Relations2d.AddFix"
2963: profile3.Relations2d.AddFix(line4)
2964: stepName = "profile3.Relations2d.AddFix"
2965: profile3.Relations2d.AddFix(line6)
2966: stepName = "profile3.Dimensions.Constraint"
2967: profile3.Dimensions.Constraint = False
2968: stepName = "profile3.Dimensions.AddLength"
2969: dimension8 = profile3.Dimensions.AddLength(line4)
2970: stepName = "profile3.Dimensions.AddLength"
2971: dimension9 = profile3.Dimensions.AddLength(line5)
2972: stepName = "profile3.End"
2973: validation10 = profile3.[End](12)
2974: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
2975: stepName = "profile3.Visible"
2976: profile3.Visible = False
2977: stepName = "helpers.BodyVolume"
2978: volume11 = BodyVolume(doc)
2979: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
2980: array52 = TypedArray("Profile", New Object() {profile3})
2981: model = doc.Models.AddFiniteExtrudedProtrusion(1, array52, PlaneSide(plane1, 2, 2), 0.01)
2982: stepName = "helpers.CheckFeature"
2983: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
2984: stepName = "model.ExtrudedProtrusions.Item"
2985: feature12 = model.ExtrudedProtrusions.Item(1)
2986: stepName = "helpers.FaceAt"
2987: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
2988: stepName = "doc.RefPlanes.AddParallelByDistance"
2989: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
2990: stepName = "doc.ProfileSets.Add"
2991: ps15 = doc.ProfileSets.Add()
2992: stepName = "ps15.Profiles.Add"
2993: profile16 = ps15.Profiles.Add(plane14)
2994: stepName = "profile16.Lines2d.AddBy2Points"
2995: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1))
2996: stepName = "profile16.Lines2d.AddBy2Points"
2997: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0025, 0), Coordinate(profile16, 0.003, 0.015, 0.0025, 1), Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1))
2998: stepName = "profile16.Lines2d.AddBy2Points"
2999: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.003, 0.015, 0.0075, 0), Coordinate(profile16, 0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1))
3000: stepName = "profile16.Lines2d.AddBy2Points"
3001: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.003, 0.015, 0.0075, 0), Coordinate(profile16, -0.003, 0.015, 0.0075, 1), Coordinate(profile16, -0.003, 0.015, 0.0025, 0), Coordinate(profile16, -0.003, 0.015, 0.0025, 1))
3002: stepName = "profile16.Relations2d.AddKeypoint"
3003: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
3004: stepName = "profile16.Relations2d.AddKeypoint"
3005: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
3006: stepName = "profile16.Relations2d.AddKeypoint"
3007: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
3008: stepName = "profile16.Relations2d.AddKeypoint"
3009: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
3010: stepName = "profile16.Relations2d.AddFix"
3011: profile16.Relations2d.AddFix(line17)
3012: stepName = "profile16.Relations2d.AddFix"
3013: profile16.Relations2d.AddFix(line19)
3014: stepName = "profile16.Dimensions.Constraint"
3015: profile16.Dimensions.Constraint = False
3016: stepName = "profile16.Dimensions.AddLength"
3017: dimension21 = profile16.Dimensions.AddLength(line17)
3018: stepName = "profile16.Dimensions.AddLength"
3019: dimension22 = profile16.Dimensions.AddLength(line18)
3020: stepName = "profile16.End"
3021: validation23 = profile16.[End](1)
3022: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
3023: stepName = "profile16.Visible"
3024: profile16.Visible = False
3025: stepName = "helpers.BodyVolume"
3026: volume25 = BodyVolume(doc)
3027: stepName = "model.ExtrudedProtrusions.AddFinite"
3028: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
3029: stepName = "helpers.CheckFeature"
3030: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
3031: stepName = "helpers.BasePlane"
3032: plane26 = BasePlane(doc, "XZ")
3033: stepName = "helpers.BodyVolume"
3034: volume28 = BodyVolume(doc)
3035: stepName = "model.MirrorCopies.Add"
3036: array53 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
3037: mirror27 = model.MirrorCopies.Add(plane26, 1, array53)
3038: stepName = "helpers.CheckFeature"
3039: CheckFeature(doc, mirror27, volume28, "add", "model.MirrorCopies.Add", False)
            Case "P10a"
3041: stepName = "helpers.BasePlane"
3042: plane1 = BasePlane(doc, "XY")
3043: stepName = "doc.ProfileSets.Add"
3044: ps2 = doc.ProfileSets.Add()
3045: stepName = "ps2.Profiles.Add"
3046: profile3 = ps2.Profiles.Add(plane1)
3047: stepName = "profile3.Lines2d.AddBy2Points"
3048: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3049: stepName = "profile3.Dimensions.Constraint"
3050: profile3.Dimensions.Constraint = False
3051: stepName = "profile3.Dimensions.AddLength"
3052: dimension5 = profile3.Dimensions.AddLength(line4)
3053: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3054: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3055: stepName = "profile3.Dimensions.Constraint"
3056: profile3.Dimensions.Constraint = False
3057: stepName = "profile3.Dimensions.AddCircularDiameter"
3058: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3059: stepName = "profile3.Lines2d.AddBy2Points"
3060: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3061: stepName = "profile3.Dimensions.Constraint"
3062: profile3.Dimensions.Constraint = False
3063: stepName = "profile3.Dimensions.AddLength"
3064: dimension9 = profile3.Dimensions.AddLength(line8)
3065: stepName = "profile3.Relations2d.AddKeypoint"
3066: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3067: stepName = "profile3.Relations2d.AddKeypoint"
3068: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3069: stepName = "profile3.Relations2d.AddFix"
3070: profile3.Relations2d.AddFix(line4)
3071: stepName = "profile3.End"
3072: validation10 = profile3.[End](12)
3073: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3074: stepName = "profile3.Visible"
3075: profile3.Visible = False
3076: stepName = "helpers.BasePlane"
3077: plane11 = BasePlane(doc, "YZ")
3078: stepName = "doc.ProfileSets.Add"
3079: ps12 = doc.ProfileSets.Add()
3080: stepName = "ps12.Profiles.Add"
3081: profile13 = ps12.Profiles.Add(plane11)
3082: stepName = "profile13.Circles2d.AddByCenterRadius"
3083: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.002)
3084: stepName = "profile13.Relations2d.AddFix"
3085: profile13.Relations2d.AddFix(circle14)
3086: stepName = "profile13.Dimensions.Constraint"
3087: profile13.Dimensions.Constraint = False
3088: stepName = "profile13.Dimensions.AddCircularDiameter"
3089: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3090: stepName = "profile13.End"
3091: validation16 = profile13.[End](1)
3092: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3093: stepName = "profile13.Visible"
3094: profile13.Visible = False
3095: stepName = "helpers.BodyVolume"
3096: volume17 = BodyVolume(doc)
3097: stepName = "doc.Models.AddSweptProtrusion"
3098: array54 = TypedArray("Profile", New Object() {profile3})
3099: array55 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3100: array56 = TypedArray("Profile", New Object() {profile13})
3101: array57 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3102: array58 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3103: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array54, array55, 1, array56, array57, array58, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3104: stepName = "helpers.CheckFeature"
3105: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3106: stepName = "model.SweptProtrusions.Item"
3107: feature18 = model.SweptProtrusions.Item(1)
            Case "P10b"
3109: stepName = "helpers.BasePlane"
3110: plane1 = BasePlane(doc, "XY")
3111: stepName = "doc.ProfileSets.Add"
3112: ps2 = doc.ProfileSets.Add()
3113: stepName = "ps2.Profiles.Add"
3114: profile3 = ps2.Profiles.Add(plane1)
3115: stepName = "profile3.Lines2d.AddBy2Points"
3116: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
3117: stepName = "profile3.Dimensions.Constraint"
3118: profile3.Dimensions.Constraint = False
3119: stepName = "profile3.Dimensions.AddLength"
3120: dimension5 = profile3.Dimensions.AddLength(line4)
3121: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
3122: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1))
3123: stepName = "profile3.Dimensions.Constraint"
3124: profile3.Dimensions.Constraint = False
3125: stepName = "profile3.Dimensions.AddCircularDiameter"
3126: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
3127: stepName = "profile3.Lines2d.AddBy2Points"
3128: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.01, 0.0, 0), Coordinate(profile3, 0.04, 0.01, 0.0, 1), Coordinate(profile3, 0.04, 0.03, 0.0, 0), Coordinate(profile3, 0.04, 0.03, 0.0, 1))
3129: stepName = "profile3.Dimensions.Constraint"
3130: profile3.Dimensions.Constraint = False
3131: stepName = "profile3.Dimensions.AddLength"
3132: dimension9 = profile3.Dimensions.AddLength(line8)
3133: stepName = "profile3.Relations2d.AddKeypoint"
3134: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
3135: stepName = "profile3.Relations2d.AddKeypoint"
3136: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
3137: stepName = "profile3.Relations2d.AddFix"
3138: profile3.Relations2d.AddFix(line4)
3139: stepName = "profile3.End"
3140: validation10 = profile3.[End](12)
3141: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3142: stepName = "profile3.Visible"
3143: profile3.Visible = False
3144: stepName = "helpers.BasePlane"
3145: plane11 = BasePlane(doc, "YZ")
3146: stepName = "doc.ProfileSets.Add"
3147: ps12 = doc.ProfileSets.Add()
3148: stepName = "ps12.Profiles.Add"
3149: profile13 = ps12.Profiles.Add(plane11)
3150: stepName = "profile13.Circles2d.AddByCenterRadius"
3151: circle14 = profile13.Circles2d.AddByCenterRadius(Coordinate(profile13, 0.0, 0.0, 0.0, 0), Coordinate(profile13, 0.0, 0.0, 0.0, 1), 0.0025)
3152: stepName = "profile13.Relations2d.AddFix"
3153: profile13.Relations2d.AddFix(circle14)
3154: stepName = "profile13.Dimensions.Constraint"
3155: profile13.Dimensions.Constraint = False
3156: stepName = "profile13.Dimensions.AddCircularDiameter"
3157: dimension15 = profile13.Dimensions.AddCircularDiameter(circle14)
3158: stepName = "profile13.End"
3159: validation16 = profile13.[End](1)
3160: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
3161: stepName = "profile13.Visible"
3162: profile13.Visible = False
3163: stepName = "helpers.BodyVolume"
3164: volume17 = BodyVolume(doc)
3165: stepName = "doc.Models.AddSweptProtrusion"
3166: array59 = TypedArray("Profile", New Object() {profile3})
3167: array60 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3168: array61 = TypedArray("Profile", New Object() {profile13})
3169: array62 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3170: array63 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {0, 0})})
3171: model = TrySectionShapes(doc.Models, "AddSweptProtrusion", New Object() {1, array59, array60, 1, array61, array62, array63, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing})
3172: stepName = "helpers.CheckFeature"
3173: CheckFeature(doc, model, volume17, "add", "doc.Models.AddSweptProtrusion", True)
3174: stepName = "model.SweptProtrusions.Item"
3175: feature18 = model.SweptProtrusions.Item(1)
            Case "P11a"
3177: stepName = "helpers.BasePlane"
3178: plane1 = BasePlane(doc, "XY")
3179: stepName = "doc.ProfileSets.Add"
3180: ps2 = doc.ProfileSets.Add()
3181: stepName = "ps2.Profiles.Add"
3182: profile3 = ps2.Profiles.Add(plane1)
3183: stepName = "profile3.Lines2d.AddBy2Points"
3184: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3185: stepName = "profile3.Lines2d.AddBy2Points"
3186: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3187: stepName = "profile3.Lines2d.AddBy2Points"
3188: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3189: stepName = "profile3.Lines2d.AddBy2Points"
3190: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3191: stepName = "profile3.Relations2d.AddKeypoint"
3192: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3193: stepName = "profile3.Relations2d.AddKeypoint"
3194: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3195: stepName = "profile3.Relations2d.AddKeypoint"
3196: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3197: stepName = "profile3.Relations2d.AddKeypoint"
3198: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3199: stepName = "profile3.Relations2d.AddFix"
3200: profile3.Relations2d.AddFix(line4)
3201: stepName = "profile3.Relations2d.AddFix"
3202: profile3.Relations2d.AddFix(line6)
3203: stepName = "profile3.Dimensions.Constraint"
3204: profile3.Dimensions.Constraint = False
3205: stepName = "profile3.Dimensions.AddLength"
3206: dimension8 = profile3.Dimensions.AddLength(line4)
3207: stepName = "profile3.Dimensions.AddLength"
3208: dimension9 = profile3.Dimensions.AddLength(line5)
3209: stepName = "profile3.End"
3210: validation10 = profile3.[End](1)
3211: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3212: stepName = "profile3.Visible"
3213: profile3.Visible = False
3214: stepName = "helpers.BasePlane"
3215: plane11 = BasePlane(doc, "XY")
3216: stepName = "doc.RefPlanes.AddParallelByDistance"
3217: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 2, 2))
3218: stepName = "doc.ProfileSets.Add"
3219: ps13 = doc.ProfileSets.Add()
3220: stepName = "ps13.Profiles.Add"
3221: profile14 = ps13.Profiles.Add(plane12)
3222: stepName = "profile14.Circles2d.AddByCenterRadius"
3223: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.03, 0), Coordinate(profile14, 0.0, 0.0, 0.03, 1), 0.005)
3224: stepName = "profile14.Relations2d.AddFix"
3225: profile14.Relations2d.AddFix(circle15)
3226: stepName = "profile14.Dimensions.Constraint"
3227: profile14.Dimensions.Constraint = False
3228: stepName = "profile14.Dimensions.AddCircularDiameter"
3229: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3230: stepName = "profile14.End"
3231: validation17 = profile14.[End](1)
3232: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3233: stepName = "profile14.Visible"
3234: profile14.Visible = False
3235: stepName = "helpers.ValidateLoftSections"
3236: array64 = TypedArray("Profile", New Object() {profile3, profile14})
3237: array65 = TypedArray("Object", New Object() {plane1, plane12})
3238: ValidateLoftSections(array64, array65)
3239: stepName = "helpers.BodyVolume"
3240: volume18 = BodyVolume(doc)
3241: stepName = "doc.Models.AddLoftedProtrusion"
3242: array66 = TypedArray("Profile", New Object() {profile3, profile14})
3243: array67 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3244: array68 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3245: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array66, array67, array68, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3246: stepName = "helpers.CheckFeature"
3247: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3248: stepName = "model.LoftedProtrusions.Item"
3249: feature19 = model.LoftedProtrusions.Item(1)
            Case "P11b"
3251: stepName = "helpers.BasePlane"
3252: plane1 = BasePlane(doc, "XY")
3253: stepName = "doc.ProfileSets.Add"
3254: ps2 = doc.ProfileSets.Add()
3255: stepName = "ps2.Profiles.Add"
3256: profile3 = ps2.Profiles.Add(plane1)
3257: stepName = "profile3.Lines2d.AddBy2Points"
3258: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1))
3259: stepName = "profile3.Lines2d.AddBy2Points"
3260: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.01, 0.0, 0), Coordinate(profile3, 0.01, -0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
3261: stepName = "profile3.Lines2d.AddBy2Points"
3262: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1))
3263: stepName = "profile3.Lines2d.AddBy2Points"
3264: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.01, 0.0, 0), Coordinate(profile3, -0.01, 0.01, 0.0, 1), Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1))
3265: stepName = "profile3.Relations2d.AddKeypoint"
3266: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3267: stepName = "profile3.Relations2d.AddKeypoint"
3268: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3269: stepName = "profile3.Relations2d.AddKeypoint"
3270: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3271: stepName = "profile3.Relations2d.AddKeypoint"
3272: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3273: stepName = "profile3.Relations2d.AddFix"
3274: profile3.Relations2d.AddFix(line4)
3275: stepName = "profile3.Relations2d.AddFix"
3276: profile3.Relations2d.AddFix(line6)
3277: stepName = "profile3.Dimensions.Constraint"
3278: profile3.Dimensions.Constraint = False
3279: stepName = "profile3.Dimensions.AddLength"
3280: dimension8 = profile3.Dimensions.AddLength(line4)
3281: stepName = "profile3.Dimensions.AddLength"
3282: dimension9 = profile3.Dimensions.AddLength(line5)
3283: stepName = "profile3.End"
3284: validation10 = profile3.[End](1)
3285: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3286: stepName = "profile3.Visible"
3287: profile3.Visible = False
3288: stepName = "helpers.BasePlane"
3289: plane11 = BasePlane(doc, "XY")
3290: stepName = "doc.RefPlanes.AddParallelByDistance"
3291: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.04, PlaneSide(plane11, 2, 2))
3292: stepName = "doc.ProfileSets.Add"
3293: ps13 = doc.ProfileSets.Add()
3294: stepName = "ps13.Profiles.Add"
3295: profile14 = ps13.Profiles.Add(plane12)
3296: stepName = "profile14.Circles2d.AddByCenterRadius"
3297: circle15 = profile14.Circles2d.AddByCenterRadius(Coordinate(profile14, 0.0, 0.0, 0.04, 0), Coordinate(profile14, 0.0, 0.0, 0.04, 1), 0.005)
3298: stepName = "profile14.Relations2d.AddFix"
3299: profile14.Relations2d.AddFix(circle15)
3300: stepName = "profile14.Dimensions.Constraint"
3301: profile14.Dimensions.Constraint = False
3302: stepName = "profile14.Dimensions.AddCircularDiameter"
3303: dimension16 = profile14.Dimensions.AddCircularDiameter(circle15)
3304: stepName = "profile14.End"
3305: validation17 = profile14.[End](1)
3306: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
3307: stepName = "profile14.Visible"
3308: profile14.Visible = False
3309: stepName = "helpers.ValidateLoftSections"
3310: array69 = TypedArray("Profile", New Object() {profile3, profile14})
3311: array70 = TypedArray("Object", New Object() {plane1, plane12})
3312: ValidateLoftSections(array69, array70)
3313: stepName = "helpers.BodyVolume"
3314: volume18 = BodyVolume(doc)
3315: stepName = "doc.Models.AddLoftedProtrusion"
3316: array71 = TypedArray("Profile", New Object() {profile3, profile14})
3317: array72 = TypedArray("Int32", New Object() {ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection"), ApiConstant("FeaturePropertyConstants", "igProfileBasedCrossSection")})
3318: array73 = TypedArray("Object", New Object() {TypedArray("Double", New Object() {Coordinate(profile3, -0.01, -0.01, 0.0, 0), Coordinate(profile3, -0.01, -0.01, 0.0, 1)}), TypedArray("Double", New Object() {0, 0})})
3319: model = TrySectionShapes(doc.Models, "AddLoftedProtrusion", New Object() {2, array71, array72, array73, Nothing, ApiConstant("FeaturePropertyConstants", "igLeft"), ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, Nothing, ApiConstant("FeaturePropertyConstants", "igNone"), 0, ApiConstant("FeaturePropertyConstants", "igNone"), 0})
3320: stepName = "helpers.CheckFeature"
3321: CheckFeature(doc, model, volume18, "add", "doc.Models.AddLoftedProtrusion", True)
3322: stepName = "model.LoftedProtrusions.Item"
3323: feature19 = model.LoftedProtrusions.Item(1)
            Case "P12a"
3325: stepName = "helpers.ParametricPlate"
3326: model = ParametricPlate(doc, "plate_w", 20, 30, 10, "plate_w/2")
3327: stepName = "helpers.CheckFeature"
3328: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P12b"
3330: stepName = "helpers.ParametricPlate"
3331: model = ParametricPlate(doc, "plate_w", 25, 30, 12.5, "plate_w/2")
3332: stepName = "helpers.CheckFeature"
3333: CheckFeature(doc, model, 0.0, "add", "parametric plate", True)
            Case "P13a"
3335: stepName = "helpers.BasePlane"
3336: plane1 = BasePlane(doc, "XY")
3337: stepName = "doc.RefPlanes.AddParallelByDistance"
3338: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.015, PlaneSide(plane1, 2, 2))
3339: stepName = "doc.ProfileSets.Add"
3340: ps3 = doc.ProfileSets.Add()
3341: stepName = "ps3.Profiles.Add"
3342: profile4 = ps3.Profiles.Add(plane2)
3343: stepName = "profile4.Circles2d.AddByCenterRadius"
3344: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.015, 0), Coordinate(profile4, 0.0, 0.0, 0.015, 1), 0.005)
3345: stepName = "profile4.Relations2d.AddFix"
3346: profile4.Relations2d.AddFix(circle5)
3347: stepName = "profile4.Dimensions.Constraint"
3348: profile4.Dimensions.Constraint = False
3349: stepName = "profile4.Dimensions.AddCircularDiameter"
3350: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3351: stepName = "profile4.End"
3352: validation7 = profile4.[End](12)
3353: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3354: stepName = "profile4.Visible"
3355: profile4.Visible = False
3356: stepName = "helpers.BodyVolume"
3357: volume8 = BodyVolume(doc)
3358: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3359: array74 = TypedArray("Profile", New Object() {profile4})
3360: model = doc.Models.AddFiniteExtrudedProtrusion(1, array74, PlaneSide(plane2, 2, 2), 0.005)
3361: stepName = "helpers.CheckFeature"
3362: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3363: stepName = "model.ExtrudedProtrusions.Item"
3364: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P13b"
3366: stepName = "helpers.BasePlane"
3367: plane1 = BasePlane(doc, "XY")
3368: stepName = "doc.RefPlanes.AddParallelByDistance"
3369: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.02, PlaneSide(plane1, 2, 2))
3370: stepName = "doc.ProfileSets.Add"
3371: ps3 = doc.ProfileSets.Add()
3372: stepName = "ps3.Profiles.Add"
3373: profile4 = ps3.Profiles.Add(plane2)
3374: stepName = "profile4.Circles2d.AddByCenterRadius"
3375: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.02, 0), Coordinate(profile4, 0.0, 0.0, 0.02, 1), 0.005)
3376: stepName = "profile4.Relations2d.AddFix"
3377: profile4.Relations2d.AddFix(circle5)
3378: stepName = "profile4.Dimensions.Constraint"
3379: profile4.Dimensions.Constraint = False
3380: stepName = "profile4.Dimensions.AddCircularDiameter"
3381: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3382: stepName = "profile4.End"
3383: validation7 = profile4.[End](12)
3384: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3385: stepName = "profile4.Visible"
3386: profile4.Visible = False
3387: stepName = "helpers.BodyVolume"
3388: volume8 = BodyVolume(doc)
3389: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3390: array75 = TypedArray("Profile", New Object() {profile4})
3391: model = doc.Models.AddFiniteExtrudedProtrusion(1, array75, PlaneSide(plane2, 2, 2), 0.005)
3392: stepName = "helpers.CheckFeature"
3393: CheckFeature(doc, model, volume8, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3394: stepName = "model.ExtrudedProtrusions.Item"
3395: feature9 = model.ExtrudedProtrusions.Item(1)
            Case "P14a"
3397: stepName = "helpers.Path3D"
3398: array76 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.01})
3399: path1 = Path3D(doc, array76)
3400: stepName = "helpers.BasePlane"
3401: plane2 = BasePlane(doc, "YZ")
3402: stepName = "doc.ProfileSets.Add"
3403: ps3 = doc.ProfileSets.Add()
3404: stepName = "ps3.Profiles.Add"
3405: profile4 = ps3.Profiles.Add(plane2)
3406: stepName = "profile4.Circles2d.AddByCenterRadius"
3407: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3408: stepName = "profile4.Relations2d.AddFix"
3409: profile4.Relations2d.AddFix(circle5)
3410: stepName = "profile4.Dimensions.Constraint"
3411: profile4.Dimensions.Constraint = False
3412: stepName = "profile4.Dimensions.AddCircularDiameter"
3413: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3414: stepName = "profile4.End"
3415: validation7 = profile4.[End](1)
3416: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3417: stepName = "profile4.Visible"
3418: profile4.Visible = False
3419: stepName = "helpers.BodyVolume"
3420: volume8 = BodyVolume(doc)
3421: stepName = "helpers.Sweep3D"
3422: model = Sweep3D(doc, path1, profile4)
3423: stepName = "helpers.CheckFeature"
3424: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3425: stepName = "model.SweptProtrusions.Item"
3426: feature9 = model.SweptProtrusions.Item(1)
            Case "P14b"
3428: stepName = "helpers.Path3D"
3429: array77 = TypedArray("Double", New Object() {0.0, 0.0, 0.0, 0.02, 0.0, 0.0, 0.02, 0.02, 0.015})
3430: path1 = Path3D(doc, array77)
3431: stepName = "helpers.BasePlane"
3432: plane2 = BasePlane(doc, "YZ")
3433: stepName = "doc.ProfileSets.Add"
3434: ps3 = doc.ProfileSets.Add()
3435: stepName = "ps3.Profiles.Add"
3436: profile4 = ps3.Profiles.Add(plane2)
3437: stepName = "profile4.Circles2d.AddByCenterRadius"
3438: circle5 = profile4.Circles2d.AddByCenterRadius(Coordinate(profile4, 0.0, 0.0, 0.0, 0), Coordinate(profile4, 0.0, 0.0, 0.0, 1), 0.0015)
3439: stepName = "profile4.Relations2d.AddFix"
3440: profile4.Relations2d.AddFix(circle5)
3441: stepName = "profile4.Dimensions.Constraint"
3442: profile4.Dimensions.Constraint = False
3443: stepName = "profile4.Dimensions.AddCircularDiameter"
3444: dimension6 = profile4.Dimensions.AddCircularDiameter(circle5)
3445: stepName = "profile4.End"
3446: validation7 = profile4.[End](1)
3447: If CInt(validation7) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation7))
3448: stepName = "profile4.Visible"
3449: profile4.Visible = False
3450: stepName = "helpers.BodyVolume"
3451: volume8 = BodyVolume(doc)
3452: stepName = "helpers.Sweep3D"
3453: model = Sweep3D(doc, path1, profile4)
3454: stepName = "helpers.CheckFeature"
3455: CheckFeature(doc, model, volume8, "add", "doc.Models.AddSweptProtrusion", True)
3456: stepName = "model.SweptProtrusions.Item"
3457: feature9 = model.SweptProtrusions.Item(1)
            Case "P15a"
3459: stepName = "helpers.BasePlane"
3460: plane1 = BasePlane(doc, "XY")
3461: stepName = "doc.ProfileSets.Add"
3462: ps2 = doc.ProfileSets.Add()
3463: stepName = "ps2.Profiles.Add"
3464: profile3 = ps2.Profiles.Add(plane1)
3465: stepName = "profile3.Lines2d.AddBy2Points"
3466: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3467: stepName = "profile3.Lines2d.AddBy2Points"
3468: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3469: stepName = "profile3.Lines2d.AddBy2Points"
3470: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3471: stepName = "profile3.Lines2d.AddBy2Points"
3472: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3473: stepName = "profile3.Relations2d.AddKeypoint"
3474: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3475: stepName = "profile3.Relations2d.AddKeypoint"
3476: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3477: stepName = "profile3.Relations2d.AddKeypoint"
3478: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3479: stepName = "profile3.Relations2d.AddKeypoint"
3480: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3481: stepName = "profile3.Relations2d.AddFix"
3482: profile3.Relations2d.AddFix(line4)
3483: stepName = "profile3.Relations2d.AddFix"
3484: profile3.Relations2d.AddFix(line6)
3485: stepName = "profile3.Dimensions.Constraint"
3486: profile3.Dimensions.Constraint = False
3487: stepName = "profile3.Dimensions.AddLength"
3488: dimension8 = profile3.Dimensions.AddLength(line4)
3489: stepName = "profile3.Dimensions.AddLength"
3490: dimension9 = profile3.Dimensions.AddLength(line5)
3491: stepName = "profile3.End"
3492: validation10 = profile3.[End](12)
3493: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3494: stepName = "profile3.Visible"
3495: profile3.Visible = False
3496: stepName = "helpers.BodyVolume"
3497: volume11 = BodyVolume(doc)
3498: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3499: array78 = TypedArray("Profile", New Object() {profile3})
3500: model = doc.Models.AddFiniteExtrudedProtrusion(1, array78, PlaneSide(plane1, 2, 2), 0.01)
3501: stepName = "helpers.CheckFeature"
3502: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3503: stepName = "model.ExtrudedProtrusions.Item"
3504: feature12 = model.ExtrudedProtrusions.Item(1)
3505: stepName = "helpers.ApplyAppearance"
3506: ApplyAppearance(doc, model, "red", "model")
            Case "P15b"
3508: stepName = "helpers.BasePlane"
3509: plane1 = BasePlane(doc, "XY")
3510: stepName = "doc.ProfileSets.Add"
3511: ps2 = doc.ProfileSets.Add()
3512: stepName = "ps2.Profiles.Add"
3513: profile3 = ps2.Profiles.Add(plane1)
3514: stepName = "profile3.Lines2d.AddBy2Points"
3515: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
3516: stepName = "profile3.Lines2d.AddBy2Points"
3517: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
3518: stepName = "profile3.Lines2d.AddBy2Points"
3519: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
3520: stepName = "profile3.Lines2d.AddBy2Points"
3521: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
3522: stepName = "profile3.Relations2d.AddKeypoint"
3523: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3524: stepName = "profile3.Relations2d.AddKeypoint"
3525: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3526: stepName = "profile3.Relations2d.AddKeypoint"
3527: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3528: stepName = "profile3.Relations2d.AddKeypoint"
3529: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3530: stepName = "profile3.Relations2d.AddFix"
3531: profile3.Relations2d.AddFix(line4)
3532: stepName = "profile3.Relations2d.AddFix"
3533: profile3.Relations2d.AddFix(line6)
3534: stepName = "profile3.Dimensions.Constraint"
3535: profile3.Dimensions.Constraint = False
3536: stepName = "profile3.Dimensions.AddLength"
3537: dimension8 = profile3.Dimensions.AddLength(line4)
3538: stepName = "profile3.Dimensions.AddLength"
3539: dimension9 = profile3.Dimensions.AddLength(line5)
3540: stepName = "profile3.End"
3541: validation10 = profile3.[End](12)
3542: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3543: stepName = "profile3.Visible"
3544: profile3.Visible = False
3545: stepName = "helpers.BodyVolume"
3546: volume11 = BodyVolume(doc)
3547: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3548: array79 = TypedArray("Profile", New Object() {profile3})
3549: model = doc.Models.AddFiniteExtrudedProtrusion(1, array79, PlaneSide(plane1, 2, 2), 0.01)
3550: stepName = "helpers.CheckFeature"
3551: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3552: stepName = "model.ExtrudedProtrusions.Item"
3553: feature12 = model.ExtrudedProtrusions.Item(1)
3554: stepName = "helpers.ApplyAppearance"
3555: ApplyAppearance(doc, model, "red", "model")
3556: stepName = "helpers.ApplyAppearance"
3557: ApplyAppearance(doc, model, "red", "model")
3558: stepName = "helpers.FaceAt"
3559: face13 = FaceAt(model, 0.0, 0.0, 0.01, 0, 0, 1)
3560: stepName = "helpers.ApplyAppearance"
3561: ApplyAppearance(doc, face13, "blue", "face")
            Case "P16a"
3563: stepName = "helpers.BasePlane"
3564: plane1 = BasePlane(doc, "XY")
3565: stepName = "doc.ProfileSets.Add"
3566: ps2 = doc.ProfileSets.Add()
3567: stepName = "ps2.Profiles.Add"
3568: profile3 = ps2.Profiles.Add(plane1)
3569: stepName = "profile3.Circles2d.AddByCenterRadius"
3570: circle4 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.0025)
3571: stepName = "profile3.Relations2d.AddFix"
3572: profile3.Relations2d.AddFix(circle4)
3573: stepName = "profile3.Dimensions.Constraint"
3574: profile3.Dimensions.Constraint = False
3575: stepName = "profile3.Dimensions.AddCircularDiameter"
3576: dimension5 = profile3.Dimensions.AddCircularDiameter(circle4)
3577: stepName = "profile3.End"
3578: validation6 = profile3.[End](12)
3579: If CInt(validation6) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation6))
3580: stepName = "profile3.Visible"
3581: profile3.Visible = False
3582: stepName = "helpers.BodyVolume"
3583: volume7 = BodyVolume(doc)
3584: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
3585: array80 = TypedArray("Profile", New Object() {profile3})
3586: model = doc.Models.AddFiniteExtrudedProtrusion(1, array80, PlaneSide(plane1, 2, 2), 0.02)
3587: stepName = "helpers.CheckFeature"
3588: CheckFeature(doc, model, volume7, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
3589: stepName = "model.ExtrudedProtrusions.Item"
3590: feature8 = model.ExtrudedProtrusions.Item(1)
            Case "S01a"
3592: stepName = "helpers.BasePlane"
3593: plane1 = BasePlane(doc, "XY")
3594: stepName = "doc.ProfileSets.Add"
3595: ps2 = doc.ProfileSets.Add()
3596: stepName = "ps2.Profiles.Add"
3597: profile3 = ps2.Profiles.Add(plane1)
3598: stepName = "profile3.Lines2d.AddBy2Points"
3599: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3600: stepName = "profile3.Lines2d.AddBy2Points"
3601: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3602: stepName = "profile3.Lines2d.AddBy2Points"
3603: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3604: stepName = "profile3.Lines2d.AddBy2Points"
3605: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3606: stepName = "profile3.Relations2d.AddKeypoint"
3607: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3608: stepName = "profile3.Relations2d.AddKeypoint"
3609: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3610: stepName = "profile3.Relations2d.AddKeypoint"
3611: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3612: stepName = "profile3.Relations2d.AddKeypoint"
3613: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3614: stepName = "profile3.Relations2d.AddFix"
3615: profile3.Relations2d.AddFix(line4)
3616: stepName = "profile3.Relations2d.AddFix"
3617: profile3.Relations2d.AddFix(line6)
3618: stepName = "profile3.Dimensions.Constraint"
3619: profile3.Dimensions.Constraint = False
3620: stepName = "profile3.Dimensions.AddLength"
3621: dimension8 = profile3.Dimensions.AddLength(line4)
3622: stepName = "profile3.Dimensions.AddLength"
3623: dimension9 = profile3.Dimensions.AddLength(line5)
3624: stepName = "profile3.End"
3625: validation10 = profile3.[End](12)
3626: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3627: stepName = "profile3.Visible"
3628: profile3.Visible = False
3629: stepName = "doc.SetGlobalParameter"
3630: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3631: stepName = "doc.SetGlobalParameter"
3632: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3633: stepName = "doc.SetGlobalParameter"
3634: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3635: stepName = "helpers.BodyVolume"
3636: volume11 = BodyVolume(doc)
3637: stepName = "doc.Models.AddBaseTab"
3638: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3639: stepName = "helpers.CheckFeature"
3640: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S01b"
3642: stepName = "helpers.BasePlane"
3643: plane1 = BasePlane(doc, "XY")
3644: stepName = "doc.ProfileSets.Add"
3645: ps2 = doc.ProfileSets.Add()
3646: stepName = "ps2.Profiles.Add"
3647: profile3 = ps2.Profiles.Add(plane1)
3648: stepName = "profile3.Lines2d.AddBy2Points"
3649: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3650: stepName = "profile3.Lines2d.AddBy2Points"
3651: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3652: stepName = "profile3.Lines2d.AddBy2Points"
3653: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3654: stepName = "profile3.Lines2d.AddBy2Points"
3655: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3656: stepName = "profile3.Relations2d.AddKeypoint"
3657: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3658: stepName = "profile3.Relations2d.AddKeypoint"
3659: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3660: stepName = "profile3.Relations2d.AddKeypoint"
3661: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3662: stepName = "profile3.Relations2d.AddKeypoint"
3663: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3664: stepName = "profile3.Relations2d.AddFix"
3665: profile3.Relations2d.AddFix(line4)
3666: stepName = "profile3.Relations2d.AddFix"
3667: profile3.Relations2d.AddFix(line6)
3668: stepName = "profile3.Dimensions.Constraint"
3669: profile3.Dimensions.Constraint = False
3670: stepName = "profile3.Dimensions.AddLength"
3671: dimension8 = profile3.Dimensions.AddLength(line4)
3672: stepName = "profile3.Dimensions.AddLength"
3673: dimension9 = profile3.Dimensions.AddLength(line5)
3674: stepName = "profile3.End"
3675: validation10 = profile3.[End](12)
3676: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3677: stepName = "profile3.Visible"
3678: profile3.Visible = False
3679: stepName = "doc.SetGlobalParameter"
3680: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.0025)
3681: stepName = "doc.SetGlobalParameter"
3682: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3683: stepName = "doc.SetGlobalParameter"
3684: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3685: stepName = "helpers.BodyVolume"
3686: volume11 = BodyVolume(doc)
3687: stepName = "doc.Models.AddBaseTab"
3688: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3689: stepName = "helpers.CheckFeature"
3690: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
            Case "S02a"
3692: stepName = "helpers.BasePlane"
3693: plane1 = BasePlane(doc, "XY")
3694: stepName = "doc.ProfileSets.Add"
3695: ps2 = doc.ProfileSets.Add()
3696: stepName = "ps2.Profiles.Add"
3697: profile3 = ps2.Profiles.Add(plane1)
3698: stepName = "profile3.Lines2d.AddBy2Points"
3699: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3700: stepName = "profile3.Lines2d.AddBy2Points"
3701: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3702: stepName = "profile3.Lines2d.AddBy2Points"
3703: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3704: stepName = "profile3.Lines2d.AddBy2Points"
3705: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3706: stepName = "profile3.Relations2d.AddKeypoint"
3707: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3708: stepName = "profile3.Relations2d.AddKeypoint"
3709: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3710: stepName = "profile3.Relations2d.AddKeypoint"
3711: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3712: stepName = "profile3.Relations2d.AddKeypoint"
3713: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3714: stepName = "profile3.Relations2d.AddFix"
3715: profile3.Relations2d.AddFix(line4)
3716: stepName = "profile3.Relations2d.AddFix"
3717: profile3.Relations2d.AddFix(line6)
3718: stepName = "profile3.Dimensions.Constraint"
3719: profile3.Dimensions.Constraint = False
3720: stepName = "profile3.Dimensions.AddLength"
3721: dimension8 = profile3.Dimensions.AddLength(line4)
3722: stepName = "profile3.Dimensions.AddLength"
3723: dimension9 = profile3.Dimensions.AddLength(line5)
3724: stepName = "profile3.End"
3725: validation10 = profile3.[End](12)
3726: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3727: stepName = "profile3.Visible"
3728: profile3.Visible = False
3729: stepName = "doc.SetGlobalParameter"
3730: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3731: stepName = "doc.SetGlobalParameter"
3732: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3733: stepName = "doc.SetGlobalParameter"
3734: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3735: stepName = "helpers.BodyVolume"
3736: volume11 = BodyVolume(doc)
3737: stepName = "doc.Models.AddBaseTab"
3738: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3739: stepName = "helpers.CheckFeature"
3740: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3741: stepName = "helpers.EdgeAt"
3742: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3743: stepName = "helpers.FlangeDiagnostic"
3744: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
3745: stepName = "helpers.BodyVolume"
3746: volume15 = BodyVolume(doc)
3747: stepName = "model.MultiEdgeFlanges.Add"
3748: array81 = TypedArray("Object", New Object() {edge12})
3749: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array81, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3750: stepName = "helpers.CheckFeature"
3751: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02b"
3753: stepName = "helpers.BasePlane"
3754: plane1 = BasePlane(doc, "XY")
3755: stepName = "doc.ProfileSets.Add"
3756: ps2 = doc.ProfileSets.Add()
3757: stepName = "ps2.Profiles.Add"
3758: profile3 = ps2.Profiles.Add(plane1)
3759: stepName = "profile3.Lines2d.AddBy2Points"
3760: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3761: stepName = "profile3.Lines2d.AddBy2Points"
3762: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3763: stepName = "profile3.Lines2d.AddBy2Points"
3764: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3765: stepName = "profile3.Lines2d.AddBy2Points"
3766: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3767: stepName = "profile3.Relations2d.AddKeypoint"
3768: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3769: stepName = "profile3.Relations2d.AddKeypoint"
3770: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3771: stepName = "profile3.Relations2d.AddKeypoint"
3772: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3773: stepName = "profile3.Relations2d.AddKeypoint"
3774: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3775: stepName = "profile3.Relations2d.AddFix"
3776: profile3.Relations2d.AddFix(line4)
3777: stepName = "profile3.Relations2d.AddFix"
3778: profile3.Relations2d.AddFix(line6)
3779: stepName = "profile3.Dimensions.Constraint"
3780: profile3.Dimensions.Constraint = False
3781: stepName = "profile3.Dimensions.AddLength"
3782: dimension8 = profile3.Dimensions.AddLength(line4)
3783: stepName = "profile3.Dimensions.AddLength"
3784: dimension9 = profile3.Dimensions.AddLength(line5)
3785: stepName = "profile3.End"
3786: validation10 = profile3.[End](12)
3787: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3788: stepName = "profile3.Visible"
3789: profile3.Visible = False
3790: stepName = "doc.SetGlobalParameter"
3791: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3792: stepName = "doc.SetGlobalParameter"
3793: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3794: stepName = "doc.SetGlobalParameter"
3795: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3796: stepName = "helpers.BodyVolume"
3797: volume11 = BodyVolume(doc)
3798: stepName = "doc.Models.AddBaseTab"
3799: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3800: stepName = "helpers.CheckFeature"
3801: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3802: stepName = "helpers.EdgeAt"
3803: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3804: stepName = "helpers.FlangeDiagnostic"
3805: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.025, 0.001, 0.44, 1.5707963267948966)
3806: stepName = "helpers.BodyVolume"
3807: volume15 = BodyVolume(doc)
3808: stepName = "model.MultiEdgeFlanges.Add"
3809: array82 = TypedArray("Object", New Object() {edge12})
3810: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array82, 2, 0.025, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3811: stepName = "helpers.CheckFeature"
3812: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02c"
3814: stepName = "helpers.BasePlane"
3815: plane1 = BasePlane(doc, "XY")
3816: stepName = "doc.ProfileSets.Add"
3817: ps2 = doc.ProfileSets.Add()
3818: stepName = "ps2.Profiles.Add"
3819: profile3 = ps2.Profiles.Add(plane1)
3820: stepName = "profile3.Lines2d.AddBy2Points"
3821: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3822: stepName = "profile3.Lines2d.AddBy2Points"
3823: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3824: stepName = "profile3.Lines2d.AddBy2Points"
3825: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3826: stepName = "profile3.Lines2d.AddBy2Points"
3827: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3828: stepName = "profile3.Relations2d.AddKeypoint"
3829: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3830: stepName = "profile3.Relations2d.AddKeypoint"
3831: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3832: stepName = "profile3.Relations2d.AddKeypoint"
3833: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3834: stepName = "profile3.Relations2d.AddKeypoint"
3835: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3836: stepName = "profile3.Relations2d.AddFix"
3837: profile3.Relations2d.AddFix(line4)
3838: stepName = "profile3.Relations2d.AddFix"
3839: profile3.Relations2d.AddFix(line6)
3840: stepName = "profile3.Dimensions.Constraint"
3841: profile3.Dimensions.Constraint = False
3842: stepName = "profile3.Dimensions.AddLength"
3843: dimension8 = profile3.Dimensions.AddLength(line4)
3844: stepName = "profile3.Dimensions.AddLength"
3845: dimension9 = profile3.Dimensions.AddLength(line5)
3846: stepName = "profile3.End"
3847: validation10 = profile3.[End](12)
3848: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3849: stepName = "profile3.Visible"
3850: profile3.Visible = False
3851: stepName = "doc.SetGlobalParameter"
3852: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3853: stepName = "doc.SetGlobalParameter"
3854: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3855: stepName = "doc.SetGlobalParameter"
3856: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3857: stepName = "helpers.BodyVolume"
3858: volume11 = BodyVolume(doc)
3859: stepName = "doc.Models.AddBaseTab"
3860: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3861: stepName = "helpers.CheckFeature"
3862: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3863: stepName = "helpers.EdgeAt"
3864: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3865: stepName = "helpers.FlangeDiagnostic"
3866: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.0471975511965976)
3867: stepName = "helpers.BodyVolume"
3868: volume15 = BodyVolume(doc)
3869: stepName = "model.MultiEdgeFlanges.Add"
3870: array83 = TypedArray("Object", New Object() {edge12})
3871: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array83, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.0471975511965976, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3872: stepName = "helpers.CheckFeature"
3873: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02d"
3875: stepName = "helpers.BasePlane"
3876: plane1 = BasePlane(doc, "XY")
3877: stepName = "doc.ProfileSets.Add"
3878: ps2 = doc.ProfileSets.Add()
3879: stepName = "ps2.Profiles.Add"
3880: profile3 = ps2.Profiles.Add(plane1)
3881: stepName = "profile3.Lines2d.AddBy2Points"
3882: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3883: stepName = "profile3.Lines2d.AddBy2Points"
3884: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3885: stepName = "profile3.Lines2d.AddBy2Points"
3886: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3887: stepName = "profile3.Lines2d.AddBy2Points"
3888: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3889: stepName = "profile3.Relations2d.AddKeypoint"
3890: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3891: stepName = "profile3.Relations2d.AddKeypoint"
3892: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3893: stepName = "profile3.Relations2d.AddKeypoint"
3894: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3895: stepName = "profile3.Relations2d.AddKeypoint"
3896: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3897: stepName = "profile3.Relations2d.AddFix"
3898: profile3.Relations2d.AddFix(line4)
3899: stepName = "profile3.Relations2d.AddFix"
3900: profile3.Relations2d.AddFix(line6)
3901: stepName = "profile3.Dimensions.Constraint"
3902: profile3.Dimensions.Constraint = False
3903: stepName = "profile3.Dimensions.AddLength"
3904: dimension8 = profile3.Dimensions.AddLength(line4)
3905: stepName = "profile3.Dimensions.AddLength"
3906: dimension9 = profile3.Dimensions.AddLength(line5)
3907: stepName = "profile3.End"
3908: validation10 = profile3.[End](12)
3909: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3910: stepName = "profile3.Visible"
3911: profile3.Visible = False
3912: stepName = "doc.SetGlobalParameter"
3913: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3914: stepName = "doc.SetGlobalParameter"
3915: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3916: stepName = "doc.SetGlobalParameter"
3917: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3918: stepName = "helpers.BodyVolume"
3919: volume11 = BodyVolume(doc)
3920: stepName = "doc.Models.AddBaseTab"
3921: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3922: stepName = "helpers.CheckFeature"
3923: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3924: stepName = "helpers.EdgeAt"
3925: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3926: stepName = "helpers.FlangeDiagnostic"
3927: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
3928: stepName = "helpers.BodyVolume"
3929: volume15 = BodyVolume(doc)
3930: stepName = "model.MultiEdgeFlanges.Add"
3931: array84 = TypedArray("Object", New Object() {edge12})
3932: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array84, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igInsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3933: stepName = "helpers.CheckFeature"
3934: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02e"
3936: stepName = "helpers.BasePlane"
3937: plane1 = BasePlane(doc, "XY")
3938: stepName = "doc.ProfileSets.Add"
3939: ps2 = doc.ProfileSets.Add()
3940: stepName = "ps2.Profiles.Add"
3941: profile3 = ps2.Profiles.Add(plane1)
3942: stepName = "profile3.Lines2d.AddBy2Points"
3943: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
3944: stepName = "profile3.Lines2d.AddBy2Points"
3945: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
3946: stepName = "profile3.Lines2d.AddBy2Points"
3947: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
3948: stepName = "profile3.Lines2d.AddBy2Points"
3949: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
3950: stepName = "profile3.Relations2d.AddKeypoint"
3951: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
3952: stepName = "profile3.Relations2d.AddKeypoint"
3953: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
3954: stepName = "profile3.Relations2d.AddKeypoint"
3955: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
3956: stepName = "profile3.Relations2d.AddKeypoint"
3957: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
3958: stepName = "profile3.Relations2d.AddFix"
3959: profile3.Relations2d.AddFix(line4)
3960: stepName = "profile3.Relations2d.AddFix"
3961: profile3.Relations2d.AddFix(line6)
3962: stepName = "profile3.Dimensions.Constraint"
3963: profile3.Dimensions.Constraint = False
3964: stepName = "profile3.Dimensions.AddLength"
3965: dimension8 = profile3.Dimensions.AddLength(line4)
3966: stepName = "profile3.Dimensions.AddLength"
3967: dimension9 = profile3.Dimensions.AddLength(line5)
3968: stepName = "profile3.End"
3969: validation10 = profile3.[End](12)
3970: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
3971: stepName = "profile3.Visible"
3972: profile3.Visible = False
3973: stepName = "doc.SetGlobalParameter"
3974: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
3975: stepName = "doc.SetGlobalParameter"
3976: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
3977: stepName = "doc.SetGlobalParameter"
3978: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
3979: stepName = "helpers.BodyVolume"
3980: volume11 = BodyVolume(doc)
3981: stepName = "doc.Models.AddBaseTab"
3982: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
3983: stepName = "helpers.CheckFeature"
3984: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
3985: stepName = "helpers.EdgeAt"
3986: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
3987: stepName = "helpers.FlangeDiagnostic"
3988: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
3989: stepName = "helpers.BodyVolume"
3990: volume15 = BodyVolume(doc)
3991: stepName = "model.MultiEdgeFlanges.Add"
3992: array85 = TypedArray("Object", New Object() {edge12})
3993: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array85, 2, 0.02, ApiConstant("FeaturePropertyConstants", "igOutside"), System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
3994: stepName = "helpers.CheckFeature"
3995: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
            Case "S02f"
3997: stepName = "helpers.BasePlane"
3998: plane1 = BasePlane(doc, "XY")
3999: stepName = "doc.ProfileSets.Add"
4000: ps2 = doc.ProfileSets.Add()
4001: stepName = "ps2.Profiles.Add"
4002: profile3 = ps2.Profiles.Add(plane1)
4003: stepName = "profile3.Lines2d.AddBy2Points"
4004: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4005: stepName = "profile3.Lines2d.AddBy2Points"
4006: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4007: stepName = "profile3.Lines2d.AddBy2Points"
4008: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4009: stepName = "profile3.Lines2d.AddBy2Points"
4010: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4011: stepName = "profile3.Relations2d.AddKeypoint"
4012: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4013: stepName = "profile3.Relations2d.AddKeypoint"
4014: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4015: stepName = "profile3.Relations2d.AddKeypoint"
4016: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4017: stepName = "profile3.Relations2d.AddKeypoint"
4018: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4019: stepName = "profile3.Relations2d.AddFix"
4020: profile3.Relations2d.AddFix(line4)
4021: stepName = "profile3.Relations2d.AddFix"
4022: profile3.Relations2d.AddFix(line6)
4023: stepName = "profile3.Dimensions.Constraint"
4024: profile3.Dimensions.Constraint = False
4025: stepName = "profile3.Dimensions.AddLength"
4026: dimension8 = profile3.Dimensions.AddLength(line4)
4027: stepName = "profile3.Dimensions.AddLength"
4028: dimension9 = profile3.Dimensions.AddLength(line5)
4029: stepName = "profile3.End"
4030: validation10 = profile3.[End](12)
4031: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4032: stepName = "profile3.Visible"
4033: profile3.Visible = False
4034: stepName = "doc.SetGlobalParameter"
4035: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4036: stepName = "doc.SetGlobalParameter"
4037: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4038: stepName = "doc.SetGlobalParameter"
4039: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4040: stepName = "helpers.BodyVolume"
4041: volume11 = BodyVolume(doc)
4042: stepName = "doc.Models.AddBaseTab"
4043: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4044: stepName = "helpers.CheckFeature"
4045: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4046: stepName = "helpers.EdgeAt"
4047: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4048: stepName = "helpers.FlangeExtent"
4049: extent13 = FlangeExtent(edge12, "width")
4050: stepName = "helpers.FlangeWidth1"
4051: width114 = FlangeWidth1(edge12, "width", 0.02, 0.05)
4052: stepName = "helpers.FlangeWidth2"
4053: width215 = FlangeWidth2(edge12, "width", 0.02, 0.05)
4054: stepName = "helpers.FlangeDiagnostic"
4055: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4056: stepName = "helpers.BodyVolume"
4057: volume18 = BodyVolume(doc)
4058: stepName = "model.MultiEdgeFlanges.Add"
4059: array86 = TypedArray("Object", New Object() {edge12})
4060: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array86, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4061: stepName = "helpers.CheckFeature"
4062: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
4063: stepName = "helpers.PartialFlange"
4064: PartialFlange(doc, model, 0.02, 0.05, -1.0)
            Case "S02g"
4066: stepName = "helpers.BasePlane"
4067: plane1 = BasePlane(doc, "XY")
4068: stepName = "doc.ProfileSets.Add"
4069: ps2 = doc.ProfileSets.Add()
4070: stepName = "ps2.Profiles.Add"
4071: profile3 = ps2.Profiles.Add(plane1)
4072: stepName = "profile3.Lines2d.AddBy2Points"
4073: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4074: stepName = "profile3.Lines2d.AddBy2Points"
4075: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4076: stepName = "profile3.Lines2d.AddBy2Points"
4077: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4078: stepName = "profile3.Lines2d.AddBy2Points"
4079: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4080: stepName = "profile3.Relations2d.AddKeypoint"
4081: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4082: stepName = "profile3.Relations2d.AddKeypoint"
4083: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4084: stepName = "profile3.Relations2d.AddKeypoint"
4085: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4086: stepName = "profile3.Relations2d.AddKeypoint"
4087: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4088: stepName = "profile3.Relations2d.AddFix"
4089: profile3.Relations2d.AddFix(line4)
4090: stepName = "profile3.Relations2d.AddFix"
4091: profile3.Relations2d.AddFix(line6)
4092: stepName = "profile3.Dimensions.Constraint"
4093: profile3.Dimensions.Constraint = False
4094: stepName = "profile3.Dimensions.AddLength"
4095: dimension8 = profile3.Dimensions.AddLength(line4)
4096: stepName = "profile3.Dimensions.AddLength"
4097: dimension9 = profile3.Dimensions.AddLength(line5)
4098: stepName = "profile3.End"
4099: validation10 = profile3.[End](12)
4100: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4101: stepName = "profile3.Visible"
4102: profile3.Visible = False
4103: stepName = "doc.SetGlobalParameter"
4104: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4105: stepName = "doc.SetGlobalParameter"
4106: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4107: stepName = "doc.SetGlobalParameter"
4108: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4109: stepName = "helpers.BodyVolume"
4110: volume11 = BodyVolume(doc)
4111: stepName = "doc.Models.AddBaseTab"
4112: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4113: stepName = "helpers.CheckFeature"
4114: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4115: stepName = "helpers.EdgeAt"
4116: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4117: stepName = "helpers.FlangeExtent"
4118: extent13 = FlangeExtent(edge12, "offset")
4119: stepName = "helpers.FlangeWidth1"
4120: width114 = FlangeWidth1(edge12, "offset", 0.01, 0.03)
4121: stepName = "helpers.FlangeWidth2"
4122: width215 = FlangeWidth2(edge12, "offset", 0.01, 0.03)
4123: stepName = "helpers.FlangeDiagnostic"
4124: diagnostic16 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4125: stepName = "helpers.BodyVolume"
4126: volume18 = BodyVolume(doc)
4127: stepName = "model.MultiEdgeFlanges.Add"
4128: array87 = TypedArray("Object", New Object() {edge12})
4129: flange17 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array87, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, extent13, width114, width215, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4130: stepName = "helpers.CheckFeature"
4131: CheckFeature(doc, flange17, volume18, "add", "model.MultiEdgeFlanges.Add", False)
4132: stepName = "helpers.PartialFlange"
4133: PartialFlange(doc, model, 0.01, -1.0, 0.03)
            Case "S02h"
4135: stepName = "helpers.BasePlane"
4136: plane1 = BasePlane(doc, "XY")
4137: stepName = "doc.ProfileSets.Add"
4138: ps2 = doc.ProfileSets.Add()
4139: stepName = "ps2.Profiles.Add"
4140: profile3 = ps2.Profiles.Add(plane1)
4141: stepName = "profile3.Lines2d.AddBy2Points"
4142: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4143: stepName = "profile3.Lines2d.AddBy2Points"
4144: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4145: stepName = "profile3.Lines2d.AddBy2Points"
4146: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4147: stepName = "profile3.Lines2d.AddBy2Points"
4148: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4149: stepName = "profile3.Relations2d.AddKeypoint"
4150: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4151: stepName = "profile3.Relations2d.AddKeypoint"
4152: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4153: stepName = "profile3.Relations2d.AddKeypoint"
4154: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4155: stepName = "profile3.Relations2d.AddKeypoint"
4156: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4157: stepName = "profile3.Relations2d.AddFix"
4158: profile3.Relations2d.AddFix(line4)
4159: stepName = "profile3.Relations2d.AddFix"
4160: profile3.Relations2d.AddFix(line6)
4161: stepName = "profile3.Dimensions.Constraint"
4162: profile3.Dimensions.Constraint = False
4163: stepName = "profile3.Dimensions.AddLength"
4164: dimension8 = profile3.Dimensions.AddLength(line4)
4165: stepName = "profile3.Dimensions.AddLength"
4166: dimension9 = profile3.Dimensions.AddLength(line5)
4167: stepName = "profile3.End"
4168: validation10 = profile3.[End](12)
4169: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4170: stepName = "profile3.Visible"
4171: profile3.Visible = False
4172: stepName = "doc.SetGlobalParameter"
4173: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4174: stepName = "doc.SetGlobalParameter"
4175: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4176: stepName = "doc.SetGlobalParameter"
4177: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4178: stepName = "helpers.BodyVolume"
4179: volume11 = BodyVolume(doc)
4180: stepName = "doc.Models.AddBaseTab"
4181: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4182: stepName = "helpers.CheckFeature"
4183: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4184: stepName = "helpers.EdgeAt"
4185: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4186: stepName = "helpers.FlangeDiagnostic"
4187: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4188: stepName = "helpers.BodyVolume"
4189: volume15 = BodyVolume(doc)
4190: stepName = "model.MultiEdgeFlanges.Add"
4191: array88 = TypedArray("Object", New Object() {edge12})
4192: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array88, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4193: stepName = "helpers.CheckFeature"
4194: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4195: stepName = "helpers.FlangeRelief"
4196: FlangeRelief(flange14, "default", -1.0, 0.001)
            Case "S03a"
4198: stepName = "helpers.BasePlane"
4199: plane1 = BasePlane(doc, "XY")
4200: stepName = "doc.ProfileSets.Add"
4201: ps2 = doc.ProfileSets.Add()
4202: stepName = "ps2.Profiles.Add"
4203: profile3 = ps2.Profiles.Add(plane1)
4204: stepName = "profile3.Lines2d.AddBy2Points"
4205: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4206: stepName = "profile3.Lines2d.AddBy2Points"
4207: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4208: stepName = "profile3.Lines2d.AddBy2Points"
4209: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4210: stepName = "profile3.Lines2d.AddBy2Points"
4211: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4212: stepName = "profile3.Relations2d.AddKeypoint"
4213: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4214: stepName = "profile3.Relations2d.AddKeypoint"
4215: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4216: stepName = "profile3.Relations2d.AddKeypoint"
4217: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4218: stepName = "profile3.Relations2d.AddKeypoint"
4219: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4220: stepName = "profile3.Relations2d.AddFix"
4221: profile3.Relations2d.AddFix(line4)
4222: stepName = "profile3.Relations2d.AddFix"
4223: profile3.Relations2d.AddFix(line6)
4224: stepName = "profile3.Dimensions.Constraint"
4225: profile3.Dimensions.Constraint = False
4226: stepName = "profile3.Dimensions.AddLength"
4227: dimension8 = profile3.Dimensions.AddLength(line4)
4228: stepName = "profile3.Dimensions.AddLength"
4229: dimension9 = profile3.Dimensions.AddLength(line5)
4230: stepName = "profile3.End"
4231: validation10 = profile3.[End](12)
4232: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4233: stepName = "profile3.Visible"
4234: profile3.Visible = False
4235: stepName = "doc.SetGlobalParameter"
4236: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4237: stepName = "doc.SetGlobalParameter"
4238: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4239: stepName = "doc.SetGlobalParameter"
4240: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4241: stepName = "helpers.BodyVolume"
4242: volume11 = BodyVolume(doc)
4243: stepName = "doc.Models.AddBaseTab"
4244: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4245: stepName = "helpers.CheckFeature"
4246: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4247: stepName = "helpers.BodyVolume"
4248: volume12 = BodyVolume(doc)
4249: stepName = "helpers.MultiFlange"
4250: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4251: stepName = "helpers.CheckFeature"
4252: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03b"
4254: stepName = "helpers.BasePlane"
4255: plane1 = BasePlane(doc, "XY")
4256: stepName = "doc.ProfileSets.Add"
4257: ps2 = doc.ProfileSets.Add()
4258: stepName = "ps2.Profiles.Add"
4259: profile3 = ps2.Profiles.Add(plane1)
4260: stepName = "profile3.Lines2d.AddBy2Points"
4261: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4262: stepName = "profile3.Lines2d.AddBy2Points"
4263: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4264: stepName = "profile3.Lines2d.AddBy2Points"
4265: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4266: stepName = "profile3.Lines2d.AddBy2Points"
4267: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4268: stepName = "profile3.Relations2d.AddKeypoint"
4269: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4270: stepName = "profile3.Relations2d.AddKeypoint"
4271: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4272: stepName = "profile3.Relations2d.AddKeypoint"
4273: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4274: stepName = "profile3.Relations2d.AddKeypoint"
4275: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4276: stepName = "profile3.Relations2d.AddFix"
4277: profile3.Relations2d.AddFix(line4)
4278: stepName = "profile3.Relations2d.AddFix"
4279: profile3.Relations2d.AddFix(line6)
4280: stepName = "profile3.Dimensions.Constraint"
4281: profile3.Dimensions.Constraint = False
4282: stepName = "profile3.Dimensions.AddLength"
4283: dimension8 = profile3.Dimensions.AddLength(line4)
4284: stepName = "profile3.Dimensions.AddLength"
4285: dimension9 = profile3.Dimensions.AddLength(line5)
4286: stepName = "profile3.End"
4287: validation10 = profile3.[End](12)
4288: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4289: stepName = "profile3.Visible"
4290: profile3.Visible = False
4291: stepName = "doc.SetGlobalParameter"
4292: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4293: stepName = "doc.SetGlobalParameter"
4294: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4295: stepName = "doc.SetGlobalParameter"
4296: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4297: stepName = "helpers.BodyVolume"
4298: volume11 = BodyVolume(doc)
4299: stepName = "doc.Models.AddBaseTab"
4300: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4301: stepName = "helpers.CheckFeature"
4302: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4303: stepName = "helpers.BodyVolume"
4304: volume12 = BodyVolume(doc)
4305: stepName = "helpers.MultiFlange"
4306: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""square"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4307: stepName = "helpers.CheckFeature"
4308: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03c"
4310: stepName = "helpers.BasePlane"
4311: plane1 = BasePlane(doc, "XY")
4312: stepName = "doc.ProfileSets.Add"
4313: ps2 = doc.ProfileSets.Add()
4314: stepName = "ps2.Profiles.Add"
4315: profile3 = ps2.Profiles.Add(plane1)
4316: stepName = "profile3.Lines2d.AddBy2Points"
4317: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4318: stepName = "profile3.Lines2d.AddBy2Points"
4319: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4320: stepName = "profile3.Lines2d.AddBy2Points"
4321: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4322: stepName = "profile3.Lines2d.AddBy2Points"
4323: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4324: stepName = "profile3.Relations2d.AddKeypoint"
4325: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4326: stepName = "profile3.Relations2d.AddKeypoint"
4327: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4328: stepName = "profile3.Relations2d.AddKeypoint"
4329: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4330: stepName = "profile3.Relations2d.AddKeypoint"
4331: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4332: stepName = "profile3.Relations2d.AddFix"
4333: profile3.Relations2d.AddFix(line4)
4334: stepName = "profile3.Relations2d.AddFix"
4335: profile3.Relations2d.AddFix(line6)
4336: stepName = "profile3.Dimensions.Constraint"
4337: profile3.Dimensions.Constraint = False
4338: stepName = "profile3.Dimensions.AddLength"
4339: dimension8 = profile3.Dimensions.AddLength(line4)
4340: stepName = "profile3.Dimensions.AddLength"
4341: dimension9 = profile3.Dimensions.AddLength(line5)
4342: stepName = "profile3.End"
4343: validation10 = profile3.[End](12)
4344: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4345: stepName = "profile3.Visible"
4346: profile3.Visible = False
4347: stepName = "doc.SetGlobalParameter"
4348: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4349: stepName = "doc.SetGlobalParameter"
4350: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4351: stepName = "doc.SetGlobalParameter"
4352: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4353: stepName = "helpers.BodyVolume"
4354: volume11 = BodyVolume(doc)
4355: stepName = "doc.Models.AddBaseTab"
4356: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4357: stepName = "helpers.CheckFeature"
4358: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4359: stepName = "helpers.BodyVolume"
4360: volume12 = BodyVolume(doc)
4361: stepName = "helpers.MultiFlange"
4362: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""tear"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4363: stepName = "helpers.CheckFeature"
4364: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03d"
4366: stepName = "helpers.BasePlane"
4367: plane1 = BasePlane(doc, "XY")
4368: stepName = "doc.ProfileSets.Add"
4369: ps2 = doc.ProfileSets.Add()
4370: stepName = "ps2.Profiles.Add"
4371: profile3 = ps2.Profiles.Add(plane1)
4372: stepName = "profile3.Lines2d.AddBy2Points"
4373: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4374: stepName = "profile3.Lines2d.AddBy2Points"
4375: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4376: stepName = "profile3.Lines2d.AddBy2Points"
4377: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4378: stepName = "profile3.Lines2d.AddBy2Points"
4379: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4380: stepName = "profile3.Relations2d.AddKeypoint"
4381: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4382: stepName = "profile3.Relations2d.AddKeypoint"
4383: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4384: stepName = "profile3.Relations2d.AddKeypoint"
4385: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4386: stepName = "profile3.Relations2d.AddKeypoint"
4387: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4388: stepName = "profile3.Relations2d.AddFix"
4389: profile3.Relations2d.AddFix(line4)
4390: stepName = "profile3.Relations2d.AddFix"
4391: profile3.Relations2d.AddFix(line6)
4392: stepName = "profile3.Dimensions.Constraint"
4393: profile3.Dimensions.Constraint = False
4394: stepName = "profile3.Dimensions.AddLength"
4395: dimension8 = profile3.Dimensions.AddLength(line4)
4396: stepName = "profile3.Dimensions.AddLength"
4397: dimension9 = profile3.Dimensions.AddLength(line5)
4398: stepName = "profile3.End"
4399: validation10 = profile3.[End](12)
4400: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4401: stepName = "profile3.Visible"
4402: profile3.Visible = False
4403: stepName = "doc.SetGlobalParameter"
4404: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4405: stepName = "doc.SetGlobalParameter"
4406: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4407: stepName = "doc.SetGlobalParameter"
4408: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4409: stepName = "helpers.BodyVolume"
4410: volume11 = BodyVolume(doc)
4411: stepName = "doc.Models.AddBaseTab"
4412: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4413: stepName = "helpers.CheckFeature"
4414: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4415: stepName = "helpers.BodyVolume"
4416: volume12 = BodyVolume(doc)
4417: stepName = "helpers.MultiFlange"
4418: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":5,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
4419: stepName = "helpers.CheckFeature"
4420: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S03e"
4422: stepName = "helpers.BasePlane"
4423: plane1 = BasePlane(doc, "XY")
4424: stepName = "doc.ProfileSets.Add"
4425: ps2 = doc.ProfileSets.Add()
4426: stepName = "ps2.Profiles.Add"
4427: profile3 = ps2.Profiles.Add(plane1)
4428: stepName = "profile3.Lines2d.AddBy2Points"
4429: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4430: stepName = "profile3.Lines2d.AddBy2Points"
4431: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4432: stepName = "profile3.Lines2d.AddBy2Points"
4433: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4434: stepName = "profile3.Lines2d.AddBy2Points"
4435: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4436: stepName = "profile3.Relations2d.AddKeypoint"
4437: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4438: stepName = "profile3.Relations2d.AddKeypoint"
4439: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4440: stepName = "profile3.Relations2d.AddKeypoint"
4441: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4442: stepName = "profile3.Relations2d.AddKeypoint"
4443: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4444: stepName = "profile3.Relations2d.AddFix"
4445: profile3.Relations2d.AddFix(line4)
4446: stepName = "profile3.Relations2d.AddFix"
4447: profile3.Relations2d.AddFix(line6)
4448: stepName = "profile3.Dimensions.Constraint"
4449: profile3.Dimensions.Constraint = False
4450: stepName = "profile3.Dimensions.AddLength"
4451: dimension8 = profile3.Dimensions.AddLength(line4)
4452: stepName = "profile3.Dimensions.AddLength"
4453: dimension9 = profile3.Dimensions.AddLength(line5)
4454: stepName = "profile3.End"
4455: validation10 = profile3.[End](12)
4456: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4457: stepName = "profile3.Visible"
4458: profile3.Visible = False
4459: stepName = "doc.SetGlobalParameter"
4460: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4461: stepName = "doc.SetGlobalParameter"
4462: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4463: stepName = "doc.SetGlobalParameter"
4464: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4465: stepName = "helpers.BodyVolume"
4466: volume11 = BodyVolume(doc)
4467: stepName = "doc.Models.AddBaseTab"
4468: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4469: stepName = "helpers.CheckFeature"
4470: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4471: stepName = "helpers.BodyVolume"
4472: volume12 = BodyVolume(doc)
4473: stepName = "helpers.MultiFlange"
4474: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.8}", 0.002, 0.001, 0.44)
4475: stepName = "helpers.CheckFeature"
4476: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
            Case "S04a"
4478: stepName = "helpers.BasePlane"
4479: plane1 = BasePlane(doc, "XY")
4480: stepName = "doc.ProfileSets.Add"
4481: ps2 = doc.ProfileSets.Add()
4482: stepName = "ps2.Profiles.Add"
4483: profile3 = ps2.Profiles.Add(plane1)
4484: stepName = "profile3.Lines2d.AddBy2Points"
4485: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4486: stepName = "profile3.Lines2d.AddBy2Points"
4487: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4488: stepName = "profile3.Lines2d.AddBy2Points"
4489: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4490: stepName = "profile3.Lines2d.AddBy2Points"
4491: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4492: stepName = "profile3.Relations2d.AddKeypoint"
4493: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4494: stepName = "profile3.Relations2d.AddKeypoint"
4495: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4496: stepName = "profile3.Relations2d.AddKeypoint"
4497: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4498: stepName = "profile3.Relations2d.AddKeypoint"
4499: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4500: stepName = "profile3.Relations2d.AddFix"
4501: profile3.Relations2d.AddFix(line4)
4502: stepName = "profile3.Relations2d.AddFix"
4503: profile3.Relations2d.AddFix(line6)
4504: stepName = "profile3.Dimensions.Constraint"
4505: profile3.Dimensions.Constraint = False
4506: stepName = "profile3.Dimensions.AddLength"
4507: dimension8 = profile3.Dimensions.AddLength(line4)
4508: stepName = "profile3.Dimensions.AddLength"
4509: dimension9 = profile3.Dimensions.AddLength(line5)
4510: stepName = "profile3.End"
4511: validation10 = profile3.[End](12)
4512: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4513: stepName = "profile3.Visible"
4514: profile3.Visible = False
4515: stepName = "doc.SetGlobalParameter"
4516: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4517: stepName = "doc.SetGlobalParameter"
4518: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4519: stepName = "doc.SetGlobalParameter"
4520: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4521: stepName = "helpers.BodyVolume"
4522: volume11 = BodyVolume(doc)
4523: stepName = "doc.Models.AddBaseTab"
4524: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4525: stepName = "helpers.CheckFeature"
4526: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4527: stepName = "helpers.EdgeAt"
4528: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4529: stepName = "helpers.FlangeDiagnostic"
4530: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4531: stepName = "helpers.BodyVolume"
4532: volume15 = BodyVolume(doc)
4533: stepName = "model.MultiEdgeFlanges.Add"
4534: array89 = TypedArray("Object", New Object() {edge12})
4535: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array89, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4536: stepName = "helpers.CheckFeature"
4537: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4538: stepName = "helpers.BodyVolume"
4539: volume16 = BodyVolume(doc)
4540: stepName = "helpers.MakeHem"
4541: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.008, 0.002, 0.44)
4542: stepName = "helpers.CheckFeature"
4543: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04b"
4545: stepName = "helpers.BasePlane"
4546: plane1 = BasePlane(doc, "XY")
4547: stepName = "doc.ProfileSets.Add"
4548: ps2 = doc.ProfileSets.Add()
4549: stepName = "ps2.Profiles.Add"
4550: profile3 = ps2.Profiles.Add(plane1)
4551: stepName = "profile3.Lines2d.AddBy2Points"
4552: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4553: stepName = "profile3.Lines2d.AddBy2Points"
4554: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4555: stepName = "profile3.Lines2d.AddBy2Points"
4556: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4557: stepName = "profile3.Lines2d.AddBy2Points"
4558: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4559: stepName = "profile3.Relations2d.AddKeypoint"
4560: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4561: stepName = "profile3.Relations2d.AddKeypoint"
4562: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4563: stepName = "profile3.Relations2d.AddKeypoint"
4564: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4565: stepName = "profile3.Relations2d.AddKeypoint"
4566: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4567: stepName = "profile3.Relations2d.AddFix"
4568: profile3.Relations2d.AddFix(line4)
4569: stepName = "profile3.Relations2d.AddFix"
4570: profile3.Relations2d.AddFix(line6)
4571: stepName = "profile3.Dimensions.Constraint"
4572: profile3.Dimensions.Constraint = False
4573: stepName = "profile3.Dimensions.AddLength"
4574: dimension8 = profile3.Dimensions.AddLength(line4)
4575: stepName = "profile3.Dimensions.AddLength"
4576: dimension9 = profile3.Dimensions.AddLength(line5)
4577: stepName = "profile3.End"
4578: validation10 = profile3.[End](12)
4579: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4580: stepName = "profile3.Visible"
4581: profile3.Visible = False
4582: stepName = "doc.SetGlobalParameter"
4583: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4584: stepName = "doc.SetGlobalParameter"
4585: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4586: stepName = "doc.SetGlobalParameter"
4587: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4588: stepName = "helpers.BodyVolume"
4589: volume11 = BodyVolume(doc)
4590: stepName = "doc.Models.AddBaseTab"
4591: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4592: stepName = "helpers.CheckFeature"
4593: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4594: stepName = "helpers.EdgeAt"
4595: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4596: stepName = "helpers.FlangeDiagnostic"
4597: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4598: stepName = "helpers.BodyVolume"
4599: volume15 = BodyVolume(doc)
4600: stepName = "model.MultiEdgeFlanges.Add"
4601: array90 = TypedArray("Object", New Object() {edge12})
4602: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array90, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4603: stepName = "helpers.CheckFeature"
4604: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4605: stepName = "helpers.BodyVolume"
4606: volume16 = BodyVolume(doc)
4607: stepName = "helpers.MakeHem"
4608: hem17 = MakeHem(doc, model, "single", "-Y", 0.0015, 0.008, 0.002, 0.44)
4609: stepName = "helpers.CheckFeature"
4610: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04c"
4612: stepName = "helpers.BasePlane"
4613: plane1 = BasePlane(doc, "XY")
4614: stepName = "doc.ProfileSets.Add"
4615: ps2 = doc.ProfileSets.Add()
4616: stepName = "ps2.Profiles.Add"
4617: profile3 = ps2.Profiles.Add(plane1)
4618: stepName = "profile3.Lines2d.AddBy2Points"
4619: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4620: stepName = "profile3.Lines2d.AddBy2Points"
4621: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4622: stepName = "profile3.Lines2d.AddBy2Points"
4623: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4624: stepName = "profile3.Lines2d.AddBy2Points"
4625: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4626: stepName = "profile3.Relations2d.AddKeypoint"
4627: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4628: stepName = "profile3.Relations2d.AddKeypoint"
4629: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4630: stepName = "profile3.Relations2d.AddKeypoint"
4631: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4632: stepName = "profile3.Relations2d.AddKeypoint"
4633: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4634: stepName = "profile3.Relations2d.AddFix"
4635: profile3.Relations2d.AddFix(line4)
4636: stepName = "profile3.Relations2d.AddFix"
4637: profile3.Relations2d.AddFix(line6)
4638: stepName = "profile3.Dimensions.Constraint"
4639: profile3.Dimensions.Constraint = False
4640: stepName = "profile3.Dimensions.AddLength"
4641: dimension8 = profile3.Dimensions.AddLength(line4)
4642: stepName = "profile3.Dimensions.AddLength"
4643: dimension9 = profile3.Dimensions.AddLength(line5)
4644: stepName = "profile3.End"
4645: validation10 = profile3.[End](12)
4646: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4647: stepName = "profile3.Visible"
4648: profile3.Visible = False
4649: stepName = "doc.SetGlobalParameter"
4650: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4651: stepName = "doc.SetGlobalParameter"
4652: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4653: stepName = "doc.SetGlobalParameter"
4654: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4655: stepName = "helpers.BodyVolume"
4656: volume11 = BodyVolume(doc)
4657: stepName = "doc.Models.AddBaseTab"
4658: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4659: stepName = "helpers.CheckFeature"
4660: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4661: stepName = "helpers.EdgeAt"
4662: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4663: stepName = "helpers.FlangeDiagnostic"
4664: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4665: stepName = "helpers.BodyVolume"
4666: volume15 = BodyVolume(doc)
4667: stepName = "model.MultiEdgeFlanges.Add"
4668: array91 = TypedArray("Object", New Object() {edge12})
4669: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array91, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4670: stepName = "helpers.CheckFeature"
4671: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4672: stepName = "helpers.BodyVolume"
4673: volume16 = BodyVolume(doc)
4674: stepName = "helpers.MakeHem"
4675: hem17 = MakeHem(doc, model, "double", "-Y", -1.0, -1.0, 0.002, 0.44)
4676: stepName = "helpers.CheckFeature"
4677: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04d"
4679: stepName = "helpers.BasePlane"
4680: plane1 = BasePlane(doc, "XY")
4681: stepName = "doc.ProfileSets.Add"
4682: ps2 = doc.ProfileSets.Add()
4683: stepName = "ps2.Profiles.Add"
4684: profile3 = ps2.Profiles.Add(plane1)
4685: stepName = "profile3.Lines2d.AddBy2Points"
4686: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4687: stepName = "profile3.Lines2d.AddBy2Points"
4688: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4689: stepName = "profile3.Lines2d.AddBy2Points"
4690: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4691: stepName = "profile3.Lines2d.AddBy2Points"
4692: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4693: stepName = "profile3.Relations2d.AddKeypoint"
4694: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4695: stepName = "profile3.Relations2d.AddKeypoint"
4696: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4697: stepName = "profile3.Relations2d.AddKeypoint"
4698: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4699: stepName = "profile3.Relations2d.AddKeypoint"
4700: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4701: stepName = "profile3.Relations2d.AddFix"
4702: profile3.Relations2d.AddFix(line4)
4703: stepName = "profile3.Relations2d.AddFix"
4704: profile3.Relations2d.AddFix(line6)
4705: stepName = "profile3.Dimensions.Constraint"
4706: profile3.Dimensions.Constraint = False
4707: stepName = "profile3.Dimensions.AddLength"
4708: dimension8 = profile3.Dimensions.AddLength(line4)
4709: stepName = "profile3.Dimensions.AddLength"
4710: dimension9 = profile3.Dimensions.AddLength(line5)
4711: stepName = "profile3.End"
4712: validation10 = profile3.[End](12)
4713: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4714: stepName = "profile3.Visible"
4715: profile3.Visible = False
4716: stepName = "doc.SetGlobalParameter"
4717: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4718: stepName = "doc.SetGlobalParameter"
4719: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4720: stepName = "doc.SetGlobalParameter"
4721: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4722: stepName = "helpers.BodyVolume"
4723: volume11 = BodyVolume(doc)
4724: stepName = "doc.Models.AddBaseTab"
4725: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4726: stepName = "helpers.CheckFeature"
4727: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4728: stepName = "helpers.EdgeAt"
4729: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4730: stepName = "helpers.FlangeDiagnostic"
4731: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4732: stepName = "helpers.BodyVolume"
4733: volume15 = BodyVolume(doc)
4734: stepName = "model.MultiEdgeFlanges.Add"
4735: array92 = TypedArray("Object", New Object() {edge12})
4736: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array92, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4737: stepName = "helpers.CheckFeature"
4738: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4739: stepName = "helpers.BodyVolume"
4740: volume16 = BodyVolume(doc)
4741: stepName = "helpers.MakeHem"
4742: hem17 = MakeHem(doc, model, "teardrop", "-Y", -1.0, -1.0, 0.002, 0.44)
4743: stepName = "helpers.CheckFeature"
4744: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04e"
4746: stepName = "helpers.BasePlane"
4747: plane1 = BasePlane(doc, "XY")
4748: stepName = "doc.ProfileSets.Add"
4749: ps2 = doc.ProfileSets.Add()
4750: stepName = "ps2.Profiles.Add"
4751: profile3 = ps2.Profiles.Add(plane1)
4752: stepName = "profile3.Lines2d.AddBy2Points"
4753: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4754: stepName = "profile3.Lines2d.AddBy2Points"
4755: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4756: stepName = "profile3.Lines2d.AddBy2Points"
4757: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4758: stepName = "profile3.Lines2d.AddBy2Points"
4759: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4760: stepName = "profile3.Relations2d.AddKeypoint"
4761: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4762: stepName = "profile3.Relations2d.AddKeypoint"
4763: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4764: stepName = "profile3.Relations2d.AddKeypoint"
4765: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4766: stepName = "profile3.Relations2d.AddKeypoint"
4767: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4768: stepName = "profile3.Relations2d.AddFix"
4769: profile3.Relations2d.AddFix(line4)
4770: stepName = "profile3.Relations2d.AddFix"
4771: profile3.Relations2d.AddFix(line6)
4772: stepName = "profile3.Dimensions.Constraint"
4773: profile3.Dimensions.Constraint = False
4774: stepName = "profile3.Dimensions.AddLength"
4775: dimension8 = profile3.Dimensions.AddLength(line4)
4776: stepName = "profile3.Dimensions.AddLength"
4777: dimension9 = profile3.Dimensions.AddLength(line5)
4778: stepName = "profile3.End"
4779: validation10 = profile3.[End](12)
4780: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4781: stepName = "profile3.Visible"
4782: profile3.Visible = False
4783: stepName = "doc.SetGlobalParameter"
4784: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4785: stepName = "doc.SetGlobalParameter"
4786: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4787: stepName = "doc.SetGlobalParameter"
4788: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4789: stepName = "helpers.BodyVolume"
4790: volume11 = BodyVolume(doc)
4791: stepName = "doc.Models.AddBaseTab"
4792: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4793: stepName = "helpers.CheckFeature"
4794: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4795: stepName = "helpers.EdgeAt"
4796: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4797: stepName = "helpers.FlangeDiagnostic"
4798: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4799: stepName = "helpers.BodyVolume"
4800: volume15 = BodyVolume(doc)
4801: stepName = "model.MultiEdgeFlanges.Add"
4802: array93 = TypedArray("Object", New Object() {edge12})
4803: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array93, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4804: stepName = "helpers.CheckFeature"
4805: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4806: stepName = "helpers.BodyVolume"
4807: volume16 = BodyVolume(doc)
4808: stepName = "helpers.MakeHem"
4809: hem17 = MakeHem(doc, model, "rolled", "-Y", -1.0, -1.0, 0.002, 0.44)
4810: stepName = "helpers.CheckFeature"
4811: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04f"
4813: stepName = "helpers.BasePlane"
4814: plane1 = BasePlane(doc, "XY")
4815: stepName = "doc.ProfileSets.Add"
4816: ps2 = doc.ProfileSets.Add()
4817: stepName = "ps2.Profiles.Add"
4818: profile3 = ps2.Profiles.Add(plane1)
4819: stepName = "profile3.Lines2d.AddBy2Points"
4820: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4821: stepName = "profile3.Lines2d.AddBy2Points"
4822: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4823: stepName = "profile3.Lines2d.AddBy2Points"
4824: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4825: stepName = "profile3.Lines2d.AddBy2Points"
4826: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4827: stepName = "profile3.Relations2d.AddKeypoint"
4828: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4829: stepName = "profile3.Relations2d.AddKeypoint"
4830: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4831: stepName = "profile3.Relations2d.AddKeypoint"
4832: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4833: stepName = "profile3.Relations2d.AddKeypoint"
4834: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4835: stepName = "profile3.Relations2d.AddFix"
4836: profile3.Relations2d.AddFix(line4)
4837: stepName = "profile3.Relations2d.AddFix"
4838: profile3.Relations2d.AddFix(line6)
4839: stepName = "profile3.Dimensions.Constraint"
4840: profile3.Dimensions.Constraint = False
4841: stepName = "profile3.Dimensions.AddLength"
4842: dimension8 = profile3.Dimensions.AddLength(line4)
4843: stepName = "profile3.Dimensions.AddLength"
4844: dimension9 = profile3.Dimensions.AddLength(line5)
4845: stepName = "profile3.End"
4846: validation10 = profile3.[End](12)
4847: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4848: stepName = "profile3.Visible"
4849: profile3.Visible = False
4850: stepName = "doc.SetGlobalParameter"
4851: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4852: stepName = "doc.SetGlobalParameter"
4853: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4854: stepName = "doc.SetGlobalParameter"
4855: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4856: stepName = "helpers.BodyVolume"
4857: volume11 = BodyVolume(doc)
4858: stepName = "doc.Models.AddBaseTab"
4859: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4860: stepName = "helpers.CheckFeature"
4861: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4862: stepName = "helpers.EdgeAt"
4863: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4864: stepName = "helpers.FlangeDiagnostic"
4865: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4866: stepName = "helpers.BodyVolume"
4867: volume15 = BodyVolume(doc)
4868: stepName = "model.MultiEdgeFlanges.Add"
4869: array94 = TypedArray("Object", New Object() {edge12})
4870: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array94, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4871: stepName = "helpers.CheckFeature"
4872: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4873: stepName = "helpers.BodyVolume"
4874: volume16 = BodyVolume(doc)
4875: stepName = "helpers.MakeHem"
4876: hem17 = MakeHem(doc, model, "single", "+Y", 0.001, 0.008, 0.002, 0.44)
4877: stepName = "helpers.CheckFeature"
4878: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S04g"
4880: stepName = "helpers.BasePlane"
4881: plane1 = BasePlane(doc, "XY")
4882: stepName = "doc.ProfileSets.Add"
4883: ps2 = doc.ProfileSets.Add()
4884: stepName = "ps2.Profiles.Add"
4885: profile3 = ps2.Profiles.Add(plane1)
4886: stepName = "profile3.Lines2d.AddBy2Points"
4887: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4888: stepName = "profile3.Lines2d.AddBy2Points"
4889: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4890: stepName = "profile3.Lines2d.AddBy2Points"
4891: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4892: stepName = "profile3.Lines2d.AddBy2Points"
4893: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4894: stepName = "profile3.Relations2d.AddKeypoint"
4895: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4896: stepName = "profile3.Relations2d.AddKeypoint"
4897: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4898: stepName = "profile3.Relations2d.AddKeypoint"
4899: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4900: stepName = "profile3.Relations2d.AddKeypoint"
4901: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4902: stepName = "profile3.Relations2d.AddFix"
4903: profile3.Relations2d.AddFix(line4)
4904: stepName = "profile3.Relations2d.AddFix"
4905: profile3.Relations2d.AddFix(line6)
4906: stepName = "profile3.Dimensions.Constraint"
4907: profile3.Dimensions.Constraint = False
4908: stepName = "profile3.Dimensions.AddLength"
4909: dimension8 = profile3.Dimensions.AddLength(line4)
4910: stepName = "profile3.Dimensions.AddLength"
4911: dimension9 = profile3.Dimensions.AddLength(line5)
4912: stepName = "profile3.End"
4913: validation10 = profile3.[End](12)
4914: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4915: stepName = "profile3.Visible"
4916: profile3.Visible = False
4917: stepName = "doc.SetGlobalParameter"
4918: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4919: stepName = "doc.SetGlobalParameter"
4920: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4921: stepName = "doc.SetGlobalParameter"
4922: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4923: stepName = "helpers.BodyVolume"
4924: volume11 = BodyVolume(doc)
4925: stepName = "doc.Models.AddBaseTab"
4926: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4927: stepName = "helpers.CheckFeature"
4928: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4929: stepName = "helpers.EdgeAt"
4930: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
4931: stepName = "helpers.FlangeDiagnostic"
4932: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
4933: stepName = "helpers.BodyVolume"
4934: volume15 = BodyVolume(doc)
4935: stepName = "model.MultiEdgeFlanges.Add"
4936: array95 = TypedArray("Object", New Object() {edge12})
4937: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array95, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
4938: stepName = "helpers.CheckFeature"
4939: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
4940: stepName = "helpers.BodyVolume"
4941: volume16 = BodyVolume(doc)
4942: stepName = "helpers.MakeHem"
4943: hem17 = MakeHem(doc, model, "single", "-Y", 0.001, 0.012, 0.002, 0.44)
4944: stepName = "helpers.CheckFeature"
4945: CheckFeature(doc, hem17, volume16, "add", "hem", False)
            Case "S05a"
4947: stepName = "helpers.BasePlane"
4948: plane1 = BasePlane(doc, "XY")
4949: stepName = "doc.ProfileSets.Add"
4950: ps2 = doc.ProfileSets.Add()
4951: stepName = "ps2.Profiles.Add"
4952: profile3 = ps2.Profiles.Add(plane1)
4953: stepName = "profile3.Lines2d.AddBy2Points"
4954: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
4955: stepName = "profile3.Lines2d.AddBy2Points"
4956: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
4957: stepName = "profile3.Lines2d.AddBy2Points"
4958: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
4959: stepName = "profile3.Lines2d.AddBy2Points"
4960: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
4961: stepName = "profile3.Relations2d.AddKeypoint"
4962: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
4963: stepName = "profile3.Relations2d.AddKeypoint"
4964: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
4965: stepName = "profile3.Relations2d.AddKeypoint"
4966: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
4967: stepName = "profile3.Relations2d.AddKeypoint"
4968: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
4969: stepName = "profile3.Relations2d.AddFix"
4970: profile3.Relations2d.AddFix(line4)
4971: stepName = "profile3.Relations2d.AddFix"
4972: profile3.Relations2d.AddFix(line6)
4973: stepName = "profile3.Dimensions.Constraint"
4974: profile3.Dimensions.Constraint = False
4975: stepName = "profile3.Dimensions.AddLength"
4976: dimension8 = profile3.Dimensions.AddLength(line4)
4977: stepName = "profile3.Dimensions.AddLength"
4978: dimension9 = profile3.Dimensions.AddLength(line5)
4979: stepName = "profile3.End"
4980: validation10 = profile3.[End](12)
4981: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
4982: stepName = "profile3.Visible"
4983: profile3.Visible = False
4984: stepName = "doc.SetGlobalParameter"
4985: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
4986: stepName = "doc.SetGlobalParameter"
4987: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
4988: stepName = "doc.SetGlobalParameter"
4989: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
4990: stepName = "helpers.BodyVolume"
4991: volume11 = BodyVolume(doc)
4992: stepName = "doc.Models.AddBaseTab"
4993: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
4994: stepName = "helpers.CheckFeature"
4995: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
4996: stepName = "helpers.BodyVolume"
4997: volume12 = BodyVolume(doc)
4998: stepName = "helpers.MultiFlange"
4999: corner13 = MultiFlange(doc, model, "{""edges"":[{""edge"":{""through"":[50,60,2],""dir"":""X""}},{""edge"":{""through"":[100,30,2],""dir"":""Y""}}],""height"":20,""angle"":90,""direction"":""+Z"",""height_datum"":""default"",""bend_position"":""default"",""bend_radius"":1,""corner_relief"":""round"",""corner_relief_size"":4,""corner_gap"":0.5}", 0.002, 0.001, 0.44)
5000: stepName = "helpers.CheckFeature"
5001: CheckFeature(doc, corner13, volume12, "add", "multi-edge flange", False)
5002: stepName = "helpers.MakeFlatPattern"
5003: MakeFlatPattern(doc, model)
            Case "S06a"
5005: stepName = "helpers.BasePlane"
5006: plane1 = BasePlane(doc, "XY")
5007: stepName = "doc.ProfileSets.Add"
5008: ps2 = doc.ProfileSets.Add()
5009: stepName = "ps2.Profiles.Add"
5010: profile3 = ps2.Profiles.Add(plane1)
5011: stepName = "profile3.Lines2d.AddBy2Points"
5012: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5013: stepName = "profile3.Lines2d.AddBy2Points"
5014: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5015: stepName = "profile3.Lines2d.AddBy2Points"
5016: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5017: stepName = "profile3.Lines2d.AddBy2Points"
5018: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5019: stepName = "profile3.Relations2d.AddKeypoint"
5020: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5021: stepName = "profile3.Relations2d.AddKeypoint"
5022: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5023: stepName = "profile3.Relations2d.AddKeypoint"
5024: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5025: stepName = "profile3.Relations2d.AddKeypoint"
5026: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5027: stepName = "profile3.Relations2d.AddFix"
5028: profile3.Relations2d.AddFix(line4)
5029: stepName = "profile3.Relations2d.AddFix"
5030: profile3.Relations2d.AddFix(line6)
5031: stepName = "profile3.Dimensions.Constraint"
5032: profile3.Dimensions.Constraint = False
5033: stepName = "profile3.Dimensions.AddLength"
5034: dimension8 = profile3.Dimensions.AddLength(line4)
5035: stepName = "profile3.Dimensions.AddLength"
5036: dimension9 = profile3.Dimensions.AddLength(line5)
5037: stepName = "profile3.End"
5038: validation10 = profile3.[End](12)
5039: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5040: stepName = "profile3.Visible"
5041: profile3.Visible = False
5042: stepName = "doc.SetGlobalParameter"
5043: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5044: stepName = "doc.SetGlobalParameter"
5045: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5046: stepName = "doc.SetGlobalParameter"
5047: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5048: stepName = "helpers.BodyVolume"
5049: volume11 = BodyVolume(doc)
5050: stepName = "doc.Models.AddBaseTab"
5051: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5052: stepName = "helpers.CheckFeature"
5053: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5054: stepName = "helpers.EdgeAt"
5055: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5056: stepName = "helpers.FlangeDiagnostic"
5057: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5058: stepName = "helpers.BodyVolume"
5059: volume15 = BodyVolume(doc)
5060: stepName = "model.MultiEdgeFlanges.Add"
5061: array96 = TypedArray("Object", New Object() {edge12})
5062: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array96, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5063: stepName = "helpers.CheckFeature"
5064: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5065: stepName = "helpers.FlangeRelief"
5066: FlangeRelief(flange14, "round", 0.003, -1.0)
            Case "S06b"
5068: stepName = "helpers.BasePlane"
5069: plane1 = BasePlane(doc, "XY")
5070: stepName = "doc.ProfileSets.Add"
5071: ps2 = doc.ProfileSets.Add()
5072: stepName = "ps2.Profiles.Add"
5073: profile3 = ps2.Profiles.Add(plane1)
5074: stepName = "profile3.Lines2d.AddBy2Points"
5075: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5076: stepName = "profile3.Lines2d.AddBy2Points"
5077: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5078: stepName = "profile3.Lines2d.AddBy2Points"
5079: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5080: stepName = "profile3.Lines2d.AddBy2Points"
5081: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5082: stepName = "profile3.Relations2d.AddKeypoint"
5083: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5084: stepName = "profile3.Relations2d.AddKeypoint"
5085: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5086: stepName = "profile3.Relations2d.AddKeypoint"
5087: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5088: stepName = "profile3.Relations2d.AddKeypoint"
5089: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5090: stepName = "profile3.Relations2d.AddFix"
5091: profile3.Relations2d.AddFix(line4)
5092: stepName = "profile3.Relations2d.AddFix"
5093: profile3.Relations2d.AddFix(line6)
5094: stepName = "profile3.Dimensions.Constraint"
5095: profile3.Dimensions.Constraint = False
5096: stepName = "profile3.Dimensions.AddLength"
5097: dimension8 = profile3.Dimensions.AddLength(line4)
5098: stepName = "profile3.Dimensions.AddLength"
5099: dimension9 = profile3.Dimensions.AddLength(line5)
5100: stepName = "profile3.End"
5101: validation10 = profile3.[End](12)
5102: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5103: stepName = "profile3.Visible"
5104: profile3.Visible = False
5105: stepName = "doc.SetGlobalParameter"
5106: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5107: stepName = "doc.SetGlobalParameter"
5108: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5109: stepName = "doc.SetGlobalParameter"
5110: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5111: stepName = "helpers.BodyVolume"
5112: volume11 = BodyVolume(doc)
5113: stepName = "doc.Models.AddBaseTab"
5114: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5115: stepName = "helpers.CheckFeature"
5116: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5117: stepName = "helpers.EdgeAt"
5118: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5119: stepName = "helpers.FlangeDiagnostic"
5120: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5121: stepName = "helpers.BodyVolume"
5122: volume15 = BodyVolume(doc)
5123: stepName = "model.MultiEdgeFlanges.Add"
5124: array97 = TypedArray("Object", New Object() {edge12})
5125: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array97, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5126: stepName = "helpers.CheckFeature"
5127: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5128: stepName = "helpers.FlangeRelief"
5129: FlangeRelief(flange14, "straight", 0.003, -1.0)
            Case "S06c"
5131: stepName = "helpers.BasePlane"
5132: plane1 = BasePlane(doc, "XY")
5133: stepName = "doc.ProfileSets.Add"
5134: ps2 = doc.ProfileSets.Add()
5135: stepName = "ps2.Profiles.Add"
5136: profile3 = ps2.Profiles.Add(plane1)
5137: stepName = "profile3.Lines2d.AddBy2Points"
5138: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5139: stepName = "profile3.Lines2d.AddBy2Points"
5140: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5141: stepName = "profile3.Lines2d.AddBy2Points"
5142: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5143: stepName = "profile3.Lines2d.AddBy2Points"
5144: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5145: stepName = "profile3.Relations2d.AddKeypoint"
5146: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5147: stepName = "profile3.Relations2d.AddKeypoint"
5148: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5149: stepName = "profile3.Relations2d.AddKeypoint"
5150: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5151: stepName = "profile3.Relations2d.AddKeypoint"
5152: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5153: stepName = "profile3.Relations2d.AddFix"
5154: profile3.Relations2d.AddFix(line4)
5155: stepName = "profile3.Relations2d.AddFix"
5156: profile3.Relations2d.AddFix(line6)
5157: stepName = "profile3.Dimensions.Constraint"
5158: profile3.Dimensions.Constraint = False
5159: stepName = "profile3.Dimensions.AddLength"
5160: dimension8 = profile3.Dimensions.AddLength(line4)
5161: stepName = "profile3.Dimensions.AddLength"
5162: dimension9 = profile3.Dimensions.AddLength(line5)
5163: stepName = "profile3.End"
5164: validation10 = profile3.[End](12)
5165: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5166: stepName = "profile3.Visible"
5167: profile3.Visible = False
5168: stepName = "doc.SetGlobalParameter"
5169: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5170: stepName = "doc.SetGlobalParameter"
5171: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5172: stepName = "doc.SetGlobalParameter"
5173: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5174: stepName = "helpers.BodyVolume"
5175: volume11 = BodyVolume(doc)
5176: stepName = "doc.Models.AddBaseTab"
5177: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5178: stepName = "helpers.CheckFeature"
5179: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5180: stepName = "helpers.EdgeAt"
5181: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5182: stepName = "helpers.FlangeDiagnostic"
5183: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5184: stepName = "helpers.BodyVolume"
5185: volume15 = BodyVolume(doc)
5186: stepName = "model.MultiEdgeFlanges.Add"
5187: array98 = TypedArray("Object", New Object() {edge12})
5188: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array98, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5189: stepName = "helpers.CheckFeature"
5190: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5191: stepName = "helpers.FlangeRelief"
5192: FlangeRelief(flange14, "default", 0.003, -1.0)
            Case "S06d"
5194: stepName = "helpers.BasePlane"
5195: plane1 = BasePlane(doc, "XY")
5196: stepName = "doc.ProfileSets.Add"
5197: ps2 = doc.ProfileSets.Add()
5198: stepName = "ps2.Profiles.Add"
5199: profile3 = ps2.Profiles.Add(plane1)
5200: stepName = "profile3.Lines2d.AddBy2Points"
5201: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5202: stepName = "profile3.Lines2d.AddBy2Points"
5203: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5204: stepName = "profile3.Lines2d.AddBy2Points"
5205: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5206: stepName = "profile3.Lines2d.AddBy2Points"
5207: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5208: stepName = "profile3.Relations2d.AddKeypoint"
5209: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5210: stepName = "profile3.Relations2d.AddKeypoint"
5211: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5212: stepName = "profile3.Relations2d.AddKeypoint"
5213: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5214: stepName = "profile3.Relations2d.AddKeypoint"
5215: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5216: stepName = "profile3.Relations2d.AddFix"
5217: profile3.Relations2d.AddFix(line4)
5218: stepName = "profile3.Relations2d.AddFix"
5219: profile3.Relations2d.AddFix(line6)
5220: stepName = "profile3.Dimensions.Constraint"
5221: profile3.Dimensions.Constraint = False
5222: stepName = "profile3.Dimensions.AddLength"
5223: dimension8 = profile3.Dimensions.AddLength(line4)
5224: stepName = "profile3.Dimensions.AddLength"
5225: dimension9 = profile3.Dimensions.AddLength(line5)
5226: stepName = "profile3.End"
5227: validation10 = profile3.[End](12)
5228: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5229: stepName = "profile3.Visible"
5230: profile3.Visible = False
5231: stepName = "doc.SetGlobalParameter"
5232: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5233: stepName = "doc.SetGlobalParameter"
5234: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5235: stepName = "doc.SetGlobalParameter"
5236: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5237: stepName = "helpers.BodyVolume"
5238: volume11 = BodyVolume(doc)
5239: stepName = "doc.Models.AddBaseTab"
5240: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5241: stepName = "helpers.CheckFeature"
5242: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5243: stepName = "helpers.EdgeAt"
5244: edge12 = EdgeAt(model, 0.05, 0.06, 0.002, 0)
5245: stepName = "helpers.FlangeDiagnostic"
5246: diagnostic13 = FlangeDiagnostic(model, "+Z", edge12, 2, 0.02, 0.001, 0.44, 1.5707963267948966)
5247: stepName = "helpers.BodyVolume"
5248: volume15 = BodyVolume(doc)
5249: stepName = "model.MultiEdgeFlanges.Add"
5250: array99 = TypedArray("Object", New Object() {edge12})
5251: flange14 = InvokeMultiEdgeFlange(model.MultiEdgeFlanges, New Object() {1, array99, 2, 0.02, System.Reflection.Missing.Value, System.Reflection.Missing.Value, ApiConstant("FeaturePropertyConstants", "igOutsideDimension"), ApiConstant("FlangeFeatureConstants", "seFlangeBendReliefRound"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, 1.5707963267948966, ApiConstant("FeaturePropertyConstants", "igFlangeFullEdge"), System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value, System.Reflection.Missing.Value})
5252: stepName = "helpers.CheckFeature"
5253: CheckFeature(doc, flange14, volume15, "add", "model.MultiEdgeFlanges.Add", False)
5254: stepName = "helpers.FlangeRelief"
5255: FlangeRelief(flange14, "round", -1.0, -1.0)
            Case "S07a"
5257: stepName = "helpers.BasePlane"
5258: plane1 = BasePlane(doc, "XY")
5259: stepName = "doc.ProfileSets.Add"
5260: ps2 = doc.ProfileSets.Add()
5261: stepName = "ps2.Profiles.Add"
5262: profile3 = ps2.Profiles.Add(plane1)
5263: stepName = "profile3.Lines2d.AddBy2Points"
5264: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5265: stepName = "profile3.Lines2d.AddBy2Points"
5266: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5267: stepName = "profile3.Lines2d.AddBy2Points"
5268: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5269: stepName = "profile3.Lines2d.AddBy2Points"
5270: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5271: stepName = "profile3.Relations2d.AddKeypoint"
5272: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5273: stepName = "profile3.Relations2d.AddKeypoint"
5274: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5275: stepName = "profile3.Relations2d.AddKeypoint"
5276: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5277: stepName = "profile3.Relations2d.AddKeypoint"
5278: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5279: stepName = "profile3.Relations2d.AddFix"
5280: profile3.Relations2d.AddFix(line4)
5281: stepName = "profile3.Relations2d.AddFix"
5282: profile3.Relations2d.AddFix(line6)
5283: stepName = "profile3.Dimensions.Constraint"
5284: profile3.Dimensions.Constraint = False
5285: stepName = "profile3.Dimensions.AddLength"
5286: dimension8 = profile3.Dimensions.AddLength(line4)
5287: stepName = "profile3.Dimensions.AddLength"
5288: dimension9 = profile3.Dimensions.AddLength(line5)
5289: stepName = "profile3.End"
5290: validation10 = profile3.[End](12)
5291: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5292: stepName = "profile3.Visible"
5293: profile3.Visible = False
5294: stepName = "doc.SetGlobalParameter"
5295: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5296: stepName = "doc.SetGlobalParameter"
5297: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5298: stepName = "doc.SetGlobalParameter"
5299: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5300: stepName = "helpers.BodyVolume"
5301: volume11 = BodyVolume(doc)
5302: stepName = "doc.Models.AddBaseTab"
5303: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5304: stepName = "helpers.CheckFeature"
5305: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5306: stepName = "helpers.EdgeAt"
5307: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5308: stepName = "helpers.BodyVolume"
5309: volume14 = BodyVolume(doc)
5310: stepName = "model.Rounds.Add"
5311: array100 = TypedArray("Edge", New Object() {edge12})
5312: array101 = TypedArray("Double", New Object() {0.003})
5313: round13 = model.Rounds.Add(1, array100, array101)
5314: stepName = "helpers.CheckFeature"
5315: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07b"
5317: stepName = "helpers.BasePlane"
5318: plane1 = BasePlane(doc, "XY")
5319: stepName = "doc.ProfileSets.Add"
5320: ps2 = doc.ProfileSets.Add()
5321: stepName = "ps2.Profiles.Add"
5322: profile3 = ps2.Profiles.Add(plane1)
5323: stepName = "profile3.Lines2d.AddBy2Points"
5324: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5325: stepName = "profile3.Lines2d.AddBy2Points"
5326: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5327: stepName = "profile3.Lines2d.AddBy2Points"
5328: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5329: stepName = "profile3.Lines2d.AddBy2Points"
5330: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5331: stepName = "profile3.Relations2d.AddKeypoint"
5332: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5333: stepName = "profile3.Relations2d.AddKeypoint"
5334: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5335: stepName = "profile3.Relations2d.AddKeypoint"
5336: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5337: stepName = "profile3.Relations2d.AddKeypoint"
5338: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5339: stepName = "profile3.Relations2d.AddFix"
5340: profile3.Relations2d.AddFix(line4)
5341: stepName = "profile3.Relations2d.AddFix"
5342: profile3.Relations2d.AddFix(line6)
5343: stepName = "profile3.Dimensions.Constraint"
5344: profile3.Dimensions.Constraint = False
5345: stepName = "profile3.Dimensions.AddLength"
5346: dimension8 = profile3.Dimensions.AddLength(line4)
5347: stepName = "profile3.Dimensions.AddLength"
5348: dimension9 = profile3.Dimensions.AddLength(line5)
5349: stepName = "profile3.End"
5350: validation10 = profile3.[End](12)
5351: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5352: stepName = "profile3.Visible"
5353: profile3.Visible = False
5354: stepName = "doc.SetGlobalParameter"
5355: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5356: stepName = "doc.SetGlobalParameter"
5357: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5358: stepName = "doc.SetGlobalParameter"
5359: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5360: stepName = "helpers.BodyVolume"
5361: volume11 = BodyVolume(doc)
5362: stepName = "doc.Models.AddBaseTab"
5363: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5364: stepName = "helpers.CheckFeature"
5365: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5366: stepName = "helpers.EdgeAt"
5367: edge12 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5368: stepName = "helpers.BodyVolume"
5369: volume14 = BodyVolume(doc)
5370: stepName = "model.Rounds.Add"
5371: array102 = TypedArray("Edge", New Object() {edge12})
5372: array103 = TypedArray("Double", New Object() {0.005})
5373: round13 = model.Rounds.Add(1, array102, array103)
5374: stepName = "helpers.CheckFeature"
5375: CheckFeature(doc, round13, volume14, "change", "model.Rounds.Add", False)
            Case "S07c"
5377: stepName = "helpers.BasePlane"
5378: plane1 = BasePlane(doc, "XY")
5379: stepName = "doc.ProfileSets.Add"
5380: ps2 = doc.ProfileSets.Add()
5381: stepName = "ps2.Profiles.Add"
5382: profile3 = ps2.Profiles.Add(plane1)
5383: stepName = "profile3.Lines2d.AddBy2Points"
5384: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5385: stepName = "profile3.Lines2d.AddBy2Points"
5386: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5387: stepName = "profile3.Lines2d.AddBy2Points"
5388: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5389: stepName = "profile3.Lines2d.AddBy2Points"
5390: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5391: stepName = "profile3.Relations2d.AddKeypoint"
5392: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5393: stepName = "profile3.Relations2d.AddKeypoint"
5394: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5395: stepName = "profile3.Relations2d.AddKeypoint"
5396: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5397: stepName = "profile3.Relations2d.AddKeypoint"
5398: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5399: stepName = "profile3.Relations2d.AddFix"
5400: profile3.Relations2d.AddFix(line4)
5401: stepName = "profile3.Relations2d.AddFix"
5402: profile3.Relations2d.AddFix(line6)
5403: stepName = "profile3.Dimensions.Constraint"
5404: profile3.Dimensions.Constraint = False
5405: stepName = "profile3.Dimensions.AddLength"
5406: dimension8 = profile3.Dimensions.AddLength(line4)
5407: stepName = "profile3.Dimensions.AddLength"
5408: dimension9 = profile3.Dimensions.AddLength(line5)
5409: stepName = "profile3.End"
5410: validation10 = profile3.[End](12)
5411: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5412: stepName = "profile3.Visible"
5413: profile3.Visible = False
5414: stepName = "doc.SetGlobalParameter"
5415: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5416: stepName = "doc.SetGlobalParameter"
5417: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5418: stepName = "doc.SetGlobalParameter"
5419: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5420: stepName = "helpers.BodyVolume"
5421: volume11 = BodyVolume(doc)
5422: stepName = "doc.Models.AddBaseTab"
5423: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5424: stepName = "helpers.CheckFeature"
5425: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5426: stepName = "helpers.EdgeAt"
5427: edge12 = EdgeAt(model, 0.0, 0.0, 0.001, 2)
5428: stepName = "helpers.EdgeAt"
5429: edge13 = EdgeAt(model, 0.1, 0.0, 0.001, 2)
5430: stepName = "helpers.EdgeAt"
5431: edge14 = EdgeAt(model, 0.1, 0.06, 0.001, 2)
5432: stepName = "helpers.EdgeAt"
5433: edge15 = EdgeAt(model, 0.0, 0.06, 0.001, 2)
5434: stepName = "helpers.BodyVolume"
5435: volume17 = BodyVolume(doc)
5436: stepName = "model.Rounds.Add"
5437: array104 = TypedArray("Edge", New Object() {edge12, edge13, edge14, edge15})
5438: array105 = TypedArray("Double", New Object() {0.003, 0.003, 0.003, 0.003})
5439: round16 = model.Rounds.Add(4, array104, array105)
5440: stepName = "helpers.CheckFeature"
5441: CheckFeature(doc, round16, volume17, "change", "model.Rounds.Add", False)
            Case "S13a"
5443: stepName = "helpers.BasePlane"
5444: plane1 = BasePlane(doc, "XY")
5445: stepName = "doc.ProfileSets.Add"
5446: ps2 = doc.ProfileSets.Add()
5447: stepName = "ps2.Profiles.Add"
5448: profile3 = ps2.Profiles.Add(plane1)
5449: stepName = "profile3.Lines2d.AddBy2Points"
5450: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5451: stepName = "profile3.Lines2d.AddBy2Points"
5452: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5453: stepName = "profile3.Lines2d.AddBy2Points"
5454: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5455: stepName = "profile3.Lines2d.AddBy2Points"
5456: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5457: stepName = "profile3.Relations2d.AddKeypoint"
5458: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5459: stepName = "profile3.Relations2d.AddKeypoint"
5460: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5461: stepName = "profile3.Relations2d.AddKeypoint"
5462: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5463: stepName = "profile3.Relations2d.AddKeypoint"
5464: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5465: stepName = "profile3.Relations2d.AddFix"
5466: profile3.Relations2d.AddFix(line4)
5467: stepName = "profile3.Relations2d.AddFix"
5468: profile3.Relations2d.AddFix(line6)
5469: stepName = "profile3.Dimensions.Constraint"
5470: profile3.Dimensions.Constraint = False
5471: stepName = "profile3.Dimensions.AddLength"
5472: dimension8 = profile3.Dimensions.AddLength(line4)
5473: stepName = "profile3.Dimensions.AddLength"
5474: dimension9 = profile3.Dimensions.AddLength(line5)
5475: stepName = "profile3.End"
5476: validation10 = profile3.[End](12)
5477: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5478: stepName = "profile3.Visible"
5479: profile3.Visible = False
5480: stepName = "doc.SetGlobalParameter"
5481: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5482: stepName = "doc.SetGlobalParameter"
5483: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5484: stepName = "doc.SetGlobalParameter"
5485: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5486: stepName = "helpers.BodyVolume"
5487: volume11 = BodyVolume(doc)
5488: stepName = "doc.Models.AddBaseTab"
5489: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5490: stepName = "helpers.CheckFeature"
5491: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5492: stepName = "helpers.FaceAt"
5493: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5494: stepName = "doc.RefPlanes.AddParallelByDistance"
5495: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5496: stepName = "doc.ProfileSets.Add"
5497: ps14 = doc.ProfileSets.Add()
5498: stepName = "ps14.Profiles.Add"
5499: profile15 = ps14.Profiles.Add(plane13)
5500: stepName = "profile15.Holes2d.Add"
5501: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5502: stepName = "profile15.End"
5503: validation17 = profile15.[End](1)
5504: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5505: stepName = "profile15.Visible"
5506: profile15.Visible = False
5507: stepName = "doc.HoleDataCollection.Add"
5508: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5509: stepName = "helpers.BodyVolume"
5510: volume20 = BodyVolume(doc)
5511: stepName = "model.Holes.AddThroughAll"
5512: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5513: stepName = "helpers.CheckFeature"
5514: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
            Case "S13b"
5516: stepName = "helpers.BasePlane"
5517: plane1 = BasePlane(doc, "XY")
5518: stepName = "doc.ProfileSets.Add"
5519: ps2 = doc.ProfileSets.Add()
5520: stepName = "ps2.Profiles.Add"
5521: profile3 = ps2.Profiles.Add(plane1)
5522: stepName = "profile3.Lines2d.AddBy2Points"
5523: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5524: stepName = "profile3.Lines2d.AddBy2Points"
5525: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5526: stepName = "profile3.Lines2d.AddBy2Points"
5527: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5528: stepName = "profile3.Lines2d.AddBy2Points"
5529: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5530: stepName = "profile3.Relations2d.AddKeypoint"
5531: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5532: stepName = "profile3.Relations2d.AddKeypoint"
5533: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5534: stepName = "profile3.Relations2d.AddKeypoint"
5535: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5536: stepName = "profile3.Relations2d.AddKeypoint"
5537: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5538: stepName = "profile3.Relations2d.AddFix"
5539: profile3.Relations2d.AddFix(line4)
5540: stepName = "profile3.Relations2d.AddFix"
5541: profile3.Relations2d.AddFix(line6)
5542: stepName = "profile3.Dimensions.Constraint"
5543: profile3.Dimensions.Constraint = False
5544: stepName = "profile3.Dimensions.AddLength"
5545: dimension8 = profile3.Dimensions.AddLength(line4)
5546: stepName = "profile3.Dimensions.AddLength"
5547: dimension9 = profile3.Dimensions.AddLength(line5)
5548: stepName = "profile3.End"
5549: validation10 = profile3.[End](12)
5550: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5551: stepName = "profile3.Visible"
5552: profile3.Visible = False
5553: stepName = "doc.SetGlobalParameter"
5554: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5555: stepName = "doc.SetGlobalParameter"
5556: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5557: stepName = "doc.SetGlobalParameter"
5558: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5559: stepName = "helpers.BodyVolume"
5560: volume11 = BodyVolume(doc)
5561: stepName = "doc.Models.AddBaseTab"
5562: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5563: stepName = "helpers.CheckFeature"
5564: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5565: stepName = "helpers.FaceAt"
5566: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5567: stepName = "doc.RefPlanes.AddParallelByDistance"
5568: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5569: stepName = "doc.ProfileSets.Add"
5570: ps14 = doc.ProfileSets.Add()
5571: stepName = "ps14.Profiles.Add"
5572: profile15 = ps14.Profiles.Add(plane13)
5573: stepName = "profile15.Holes2d.Add"
5574: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5575: stepName = "profile15.End"
5576: validation17 = profile15.[End](1)
5577: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5578: stepName = "profile15.Visible"
5579: profile15.Visible = False
5580: stepName = "doc.HoleDataCollection.Add"
5581: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5582: stepName = "helpers.BodyVolume"
5583: volume20 = BodyVolume(doc)
5584: stepName = "model.Holes.AddThroughAll"
5585: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5586: stepName = "helpers.CheckFeature"
5587: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5588: stepName = "helpers.BasePlane"
5589: plane21 = BasePlane(doc, "XY")
5590: stepName = "helpers.BodyVolume"
5591: volume23 = BodyVolume(doc)
5592: stepName = "model.Patterns.AddByRectangular"
5593: array106 = TypedArray("Hole", New Object() {hole19})
5594: pattern22 = model.Patterns.AddByRectangular(1, array106, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5595: stepName = "helpers.CheckFeature"
5596: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
            Case "S13c"
5598: stepName = "helpers.BasePlane"
5599: plane1 = BasePlane(doc, "XY")
5600: stepName = "doc.ProfileSets.Add"
5601: ps2 = doc.ProfileSets.Add()
5602: stepName = "ps2.Profiles.Add"
5603: profile3 = ps2.Profiles.Add(plane1)
5604: stepName = "profile3.Lines2d.AddBy2Points"
5605: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5606: stepName = "profile3.Lines2d.AddBy2Points"
5607: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5608: stepName = "profile3.Lines2d.AddBy2Points"
5609: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5610: stepName = "profile3.Lines2d.AddBy2Points"
5611: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5612: stepName = "profile3.Relations2d.AddKeypoint"
5613: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5614: stepName = "profile3.Relations2d.AddKeypoint"
5615: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5616: stepName = "profile3.Relations2d.AddKeypoint"
5617: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5618: stepName = "profile3.Relations2d.AddKeypoint"
5619: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5620: stepName = "profile3.Relations2d.AddFix"
5621: profile3.Relations2d.AddFix(line4)
5622: stepName = "profile3.Relations2d.AddFix"
5623: profile3.Relations2d.AddFix(line6)
5624: stepName = "profile3.Dimensions.Constraint"
5625: profile3.Dimensions.Constraint = False
5626: stepName = "profile3.Dimensions.AddLength"
5627: dimension8 = profile3.Dimensions.AddLength(line4)
5628: stepName = "profile3.Dimensions.AddLength"
5629: dimension9 = profile3.Dimensions.AddLength(line5)
5630: stepName = "profile3.End"
5631: validation10 = profile3.[End](12)
5632: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5633: stepName = "profile3.Visible"
5634: profile3.Visible = False
5635: stepName = "doc.SetGlobalParameter"
5636: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5637: stepName = "doc.SetGlobalParameter"
5638: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5639: stepName = "doc.SetGlobalParameter"
5640: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5641: stepName = "helpers.BodyVolume"
5642: volume11 = BodyVolume(doc)
5643: stepName = "doc.Models.AddBaseTab"
5644: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5645: stepName = "helpers.CheckFeature"
5646: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5647: stepName = "helpers.FaceAt"
5648: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5649: stepName = "doc.RefPlanes.AddParallelByDistance"
5650: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5651: stepName = "doc.ProfileSets.Add"
5652: ps14 = doc.ProfileSets.Add()
5653: stepName = "ps14.Profiles.Add"
5654: profile15 = ps14.Profiles.Add(plane13)
5655: stepName = "profile15.Holes2d.Add"
5656: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5657: stepName = "profile15.End"
5658: validation17 = profile15.[End](1)
5659: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5660: stepName = "profile15.Visible"
5661: profile15.Visible = False
5662: stepName = "doc.HoleDataCollection.Add"
5663: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5664: stepName = "helpers.BodyVolume"
5665: volume20 = BodyVolume(doc)
5666: stepName = "model.Holes.AddThroughAll"
5667: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5668: stepName = "helpers.CheckFeature"
5669: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5670: stepName = "helpers.BasePlane"
5671: plane21 = BasePlane(doc, "XY")
5672: stepName = "helpers.BodyVolume"
5673: volume23 = BodyVolume(doc)
5674: stepName = "model.Patterns.AddByRectangular"
5675: array107 = TypedArray("Hole", New Object() {hole19})
5676: pattern22 = model.Patterns.AddByRectangular(1, array107, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5677: stepName = "helpers.CheckFeature"
5678: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5679: stepName = "helpers.BasePlane"
5680: plane24 = BasePlane(doc, "YZ")
5681: stepName = "doc.RefPlanes.AddParallelByDistance"
5682: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5683: stepName = "helpers.BasePlane"
5684: plane26 = BasePlane(doc, "YZ")
5685: stepName = "doc.RefPlanes.AddParallelByDistance"
5686: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5687: stepName = "helpers.BodyVolume"
5688: volume29 = BodyVolume(doc)
5689: stepName = "model.MirrorCopies.Add"
5690: array108 = TypedArray("Object", New Object() {hole19, pattern22})
5691: mirror28 = model.MirrorCopies.Add(plane27, 2, array108)
5692: stepName = "helpers.CheckFeature"
5693: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
            Case "S13d"
5695: stepName = "helpers.BasePlane"
5696: plane1 = BasePlane(doc, "XY")
5697: stepName = "doc.ProfileSets.Add"
5698: ps2 = doc.ProfileSets.Add()
5699: stepName = "ps2.Profiles.Add"
5700: profile3 = ps2.Profiles.Add(plane1)
5701: stepName = "profile3.Lines2d.AddBy2Points"
5702: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1))
5703: stepName = "profile3.Lines2d.AddBy2Points"
5704: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.0, 0.0, 0), Coordinate(profile3, 0.1, 0.0, 0.0, 1), Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1))
5705: stepName = "profile3.Lines2d.AddBy2Points"
5706: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.1, 0.06, 0.0, 0), Coordinate(profile3, 0.1, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1))
5707: stepName = "profile3.Lines2d.AddBy2Points"
5708: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.06, 0.0, 0), Coordinate(profile3, 0.0, 0.06, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
5709: stepName = "profile3.Relations2d.AddKeypoint"
5710: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
5711: stepName = "profile3.Relations2d.AddKeypoint"
5712: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
5713: stepName = "profile3.Relations2d.AddKeypoint"
5714: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
5715: stepName = "profile3.Relations2d.AddKeypoint"
5716: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
5717: stepName = "profile3.Relations2d.AddFix"
5718: profile3.Relations2d.AddFix(line4)
5719: stepName = "profile3.Relations2d.AddFix"
5720: profile3.Relations2d.AddFix(line6)
5721: stepName = "profile3.Dimensions.Constraint"
5722: profile3.Dimensions.Constraint = False
5723: stepName = "profile3.Dimensions.AddLength"
5724: dimension8 = profile3.Dimensions.AddLength(line4)
5725: stepName = "profile3.Dimensions.AddLength"
5726: dimension9 = profile3.Dimensions.AddLength(line5)
5727: stepName = "profile3.End"
5728: validation10 = profile3.[End](12)
5729: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
5730: stepName = "profile3.Visible"
5731: profile3.Visible = False
5732: stepName = "doc.SetGlobalParameter"
5733: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalMaterialThickness"), 0.002)
5734: stepName = "doc.SetGlobalParameter"
5735: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalBendRadius"), 0.001)
5736: stepName = "doc.SetGlobalParameter"
5737: doc.SetGlobalParameter(ApiConstant("SheetMetalGlobalConstants", "seSheetMetalGlobalNeutralFactor"), 0.44)
5738: stepName = "helpers.BodyVolume"
5739: volume11 = BodyVolume(doc)
5740: stepName = "doc.Models.AddBaseTab"
5741: model = doc.Models.AddBaseTab(profile3, PlaneSide(plane1, 2, 2))
5742: stepName = "helpers.CheckFeature"
5743: CheckFeature(doc, model, volume11, "add", "doc.Models.AddBaseTab", True)
5744: stepName = "helpers.FaceAt"
5745: face12 = FaceAt(model, 0.01, 0.01, 0.002, 0, 0, 1)
5746: stepName = "doc.RefPlanes.AddParallelByDistance"
5747: plane13 = doc.RefPlanes.AddParallelByDistance(face12, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
5748: stepName = "doc.ProfileSets.Add"
5749: ps14 = doc.ProfileSets.Add()
5750: stepName = "ps14.Profiles.Add"
5751: profile15 = ps14.Profiles.Add(plane13)
5752: stepName = "profile15.Holes2d.Add"
5753: point16 = profile15.Holes2d.Add(Coordinate(profile15, 0.01, 0.01, 0.002, 0), Coordinate(profile15, 0.01, 0.01, 0.002, 1))
5754: stepName = "profile15.End"
5755: validation17 = profile15.[End](1)
5756: If CInt(validation17) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation17))
5757: stepName = "profile15.Visible"
5758: profile15.Visible = False
5759: stepName = "doc.HoleDataCollection.Add"
5760: holedata18 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
5761: stepName = "helpers.BodyVolume"
5762: volume20 = BodyVolume(doc)
5763: stepName = "model.Holes.AddThroughAll"
5764: hole19 = model.Holes.AddThroughAll(profile15, 1, holedata18)
5765: stepName = "helpers.CheckFeature"
5766: CheckFeature(doc, hole19, volume20, "change", "model.Holes.AddThroughAll", False)
5767: stepName = "helpers.BasePlane"
5768: plane21 = BasePlane(doc, "XY")
5769: stepName = "helpers.BodyVolume"
5770: volume23 = BodyVolume(doc)
5771: stepName = "model.Patterns.AddByRectangular"
5772: array109 = TypedArray("Hole", New Object() {hole19})
5773: pattern22 = model.Patterns.AddByRectangular(1, array109, plane21, 3, 1, 0.015, 0.015, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
5774: stepName = "helpers.CheckFeature"
5775: CheckFeature(doc, pattern22, volume23, "change", "model.Patterns.AddByRectangular", False)
5776: stepName = "helpers.BasePlane"
5777: plane24 = BasePlane(doc, "YZ")
5778: stepName = "doc.RefPlanes.AddParallelByDistance"
5779: plane25 = doc.RefPlanes.AddParallelByDistance(plane24, 0.05, PlaneSide(plane24, 0, 2))
5780: stepName = "helpers.BasePlane"
5781: plane26 = BasePlane(doc, "YZ")
5782: stepName = "doc.RefPlanes.AddParallelByDistance"
5783: plane27 = doc.RefPlanes.AddParallelByDistance(plane26, 0.05, PlaneSide(plane26, 0, 2))
5784: stepName = "helpers.BodyVolume"
5785: volume29 = BodyVolume(doc)
5786: stepName = "model.MirrorCopies.Add"
5787: array110 = TypedArray("Object", New Object() {hole19, pattern22})
5788: mirror28 = model.MirrorCopies.Add(plane27, 2, array110)
5789: stepName = "helpers.CheckFeature"
5790: CheckFeature(doc, mirror28, volume29, "change", "model.MirrorCopies.Add", False)
5791: stepName = "helpers.MakeFlatPattern"
5792: MakeFlatPattern(doc, model)
            Case "A01a"
5794: stepName = "helpers.Dependency"
5795: filename1 = Dependency("P01a")
5796: stepName = "doc.Occurrences.AddByFilename"
5797: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5798: stepName = "helpers.ClearInitialRelations"
5799: ClearInitialRelations(occurrence2)
5800: stepName = "occurrence2.PutTransform"
5801: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5802: stepName = "doc.Relations3d.AddGround"
5803: ground3 = doc.Relations3d.AddGround(occurrence2)
5804: stepName = "helpers.Dependency"
5805: filename4 = Dependency("P02a")
5806: stepName = "doc.Occurrences.AddByFilename"
5807: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5808: stepName = "helpers.ClearInitialRelations"
5809: ClearInitialRelations(occurrence5)
5810: stepName = "occurrence5.PutTransform"
5811: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5812: stepName = "helpers.CheckAssembly"
5813: CheckAssembly(doc, 2, 1, 0)
            Case "A01b"
5815: stepName = "helpers.Dependency"
5816: filename1 = Dependency("P01a")
5817: stepName = "doc.Occurrences.AddByFilename"
5818: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5819: stepName = "helpers.ClearInitialRelations"
5820: ClearInitialRelations(occurrence2)
5821: stepName = "occurrence2.PutTransform"
5822: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5823: stepName = "doc.Relations3d.AddGround"
5824: ground3 = doc.Relations3d.AddGround(occurrence2)
5825: stepName = "helpers.Dependency"
5826: filename4 = Dependency("P02a")
5827: stepName = "doc.Occurrences.AddByFilename"
5828: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5829: stepName = "helpers.ClearInitialRelations"
5830: ClearInitialRelations(occurrence5)
5831: stepName = "occurrence5.PutTransform"
5832: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5833: stepName = "ground3.Delete"
5834: ground3.Delete()
5835: stepName = "helpers.CheckAssembly"
5836: CheckAssembly(doc, 2, 0, 0)
            Case "A01c"
5838: stepName = "helpers.Dependency"
5839: filename1 = Dependency("P01a")
5840: stepName = "doc.Occurrences.AddByFilename"
5841: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5842: stepName = "helpers.ClearInitialRelations"
5843: ClearInitialRelations(occurrence2)
5844: stepName = "occurrence2.PutTransform"
5845: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5846: stepName = "doc.Relations3d.AddGround"
5847: ground3 = doc.Relations3d.AddGround(occurrence2)
5848: stepName = "helpers.Dependency"
5849: filename4 = Dependency("P02a")
5850: stepName = "doc.Occurrences.AddByFilename"
5851: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5852: stepName = "helpers.ClearInitialRelations"
5853: ClearInitialRelations(occurrence5)
5854: stepName = "occurrence5.PutTransform"
5855: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5856: stepName = "doc.Relations3d.AddGround"
5857: ground6 = doc.Relations3d.AddGround(occurrence5)
5858: stepName = "helpers.CheckAssembly"
5859: CheckAssembly(doc, 2, 2, 0)
            Case "A01d"
5861: stepName = "helpers.Dependency"
5862: filename1 = Dependency("P01a")
5863: stepName = "doc.Occurrences.AddByFilename"
5864: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5865: stepName = "helpers.ClearInitialRelations"
5866: ClearInitialRelations(occurrence2)
5867: stepName = "occurrence2.PutTransform"
5868: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5869: stepName = "doc.Relations3d.AddGround"
5870: ground3 = doc.Relations3d.AddGround(occurrence2)
5871: stepName = "helpers.Dependency"
5872: filename4 = Dependency("P02a")
5873: stepName = "doc.Occurrences.AddByFilename"
5874: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5875: stepName = "helpers.ClearInitialRelations"
5876: ClearInitialRelations(occurrence5)
5877: stepName = "occurrence5.PutTransform"
5878: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5879: stepName = "occurrence5.Visible"
5880: occurrence5.Visible = False
5881: stepName = "helpers.CheckAssembly"
5882: CheckAssembly(doc, 2, 1, 0)
            Case "A01e"
5884: stepName = "helpers.Dependency"
5885: filename1 = Dependency("P01a")
5886: stepName = "doc.Occurrences.AddByFilename"
5887: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5888: stepName = "helpers.ClearInitialRelations"
5889: ClearInitialRelations(occurrence2)
5890: stepName = "occurrence2.PutTransform"
5891: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5892: stepName = "doc.Relations3d.AddGround"
5893: ground3 = doc.Relations3d.AddGround(occurrence2)
5894: stepName = "helpers.Dependency"
5895: filename4 = Dependency("P02a")
5896: stepName = "doc.Occurrences.AddByFilename"
5897: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5898: stepName = "helpers.ClearInitialRelations"
5899: ClearInitialRelations(occurrence5)
5900: stepName = "occurrence5.PutTransform"
5901: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5902: stepName = "helpers.SuppressOccurrence"
5903: SuppressOccurrence(occurrence5, True)
5904: stepName = "helpers.CheckAssembly"
5905: CheckAssembly(doc, 1, 1, 0)
            Case "A02a"
5907: stepName = "helpers.Dependency"
5908: filename1 = Dependency("P01a")
5909: stepName = "doc.Occurrences.AddByFilename"
5910: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5911: stepName = "helpers.ClearInitialRelations"
5912: ClearInitialRelations(occurrence2)
5913: stepName = "occurrence2.PutTransform"
5914: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5915: stepName = "doc.Relations3d.AddGround"
5916: ground3 = doc.Relations3d.AddGround(occurrence2)
5917: stepName = "helpers.Dependency"
5918: filename4 = Dependency("P02a")
5919: stepName = "doc.Occurrences.AddByFilename"
5920: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5921: stepName = "helpers.ClearInitialRelations"
5922: ClearInitialRelations(occurrence5)
5923: stepName = "occurrence5.PutTransform"
5924: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5925: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5926: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5927: stepName = "helpers.FaceAt"
5928: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5929: stepName = "doc.CreateReference"
5930: reference8 = doc.CreateReference(occurrence5, face7)
5931: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5932: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5933: stepName = "helpers.FaceAt"
5934: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
5935: stepName = "doc.CreateReference"
5936: reference11 = doc.CreateReference(occurrence2, face10)
5937: stepName = "doc.Relations3d.AddPlanar"
5938: array111 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5939: array112 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
5940: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array111, array112)
5941: stepName = "relation12.FixedOffset"
5942: relation12.FixedOffset = True
5943: stepName = "relation12.Offset"
5944: relation12.Offset = 0.0
5945: stepName = "relation12.NormalsAligned"
5946: relation12.NormalsAligned = False
5947: stepName = "helpers.CheckJoint"
5948: CheckJoint(relation12, "planar", 0.0, 0.0, False)
5949: stepName = "helpers.CheckAssembly"
5950: CheckAssembly(doc, 2, 2, 1)
            Case "A02b"
5952: stepName = "helpers.Dependency"
5953: filename1 = Dependency("P01a")
5954: stepName = "doc.Occurrences.AddByFilename"
5955: occurrence2 = doc.Occurrences.AddByFilename(filename1)
5956: stepName = "helpers.ClearInitialRelations"
5957: ClearInitialRelations(occurrence2)
5958: stepName = "occurrence2.PutTransform"
5959: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
5960: stepName = "doc.Relations3d.AddGround"
5961: ground3 = doc.Relations3d.AddGround(occurrence2)
5962: stepName = "helpers.Dependency"
5963: filename4 = Dependency("P02a")
5964: stepName = "doc.Occurrences.AddByFilename"
5965: occurrence5 = doc.Occurrences.AddByFilename(filename4)
5966: stepName = "helpers.ClearInitialRelations"
5967: ClearInitialRelations(occurrence5)
5968: stepName = "occurrence5.PutTransform"
5969: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
5970: stepName = "occurrence5.OccurrenceDocument.Models.Item"
5971: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
5972: stepName = "helpers.FaceAt"
5973: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
5974: stepName = "doc.CreateReference"
5975: reference8 = doc.CreateReference(occurrence5, face7)
5976: stepName = "occurrence2.OccurrenceDocument.Models.Item"
5977: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
5978: stepName = "helpers.FaceAt"
5979: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
5980: stepName = "doc.CreateReference"
5981: reference11 = doc.CreateReference(occurrence2, face10)
5982: stepName = "doc.Relations3d.AddPlanar"
5983: array113 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
5984: array114 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
5985: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, False, array113, array114)
5986: stepName = "relation12.FixedOffset"
5987: relation12.FixedOffset = True
5988: stepName = "relation12.Offset"
5989: relation12.Offset = 0.005
5990: stepName = "relation12.NormalsAligned"
5991: relation12.NormalsAligned = False
5992: stepName = "helpers.CheckJoint"
5993: CheckJoint(relation12, "planar", 0.005, 0.0, False)
5994: stepName = "helpers.CheckAssembly"
5995: CheckAssembly(doc, 2, 2, 1)
            Case "A03a"
5997: stepName = "helpers.Dependency"
5998: filename1 = Dependency("P01a")
5999: stepName = "doc.Occurrences.AddByFilename"
6000: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6001: stepName = "helpers.ClearInitialRelations"
6002: ClearInitialRelations(occurrence2)
6003: stepName = "occurrence2.PutTransform"
6004: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6005: stepName = "doc.Relations3d.AddGround"
6006: ground3 = doc.Relations3d.AddGround(occurrence2)
6007: stepName = "helpers.Dependency"
6008: filename4 = Dependency("P02a")
6009: stepName = "doc.Occurrences.AddByFilename"
6010: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6011: stepName = "helpers.ClearInitialRelations"
6012: ClearInitialRelations(occurrence5)
6013: stepName = "occurrence5.PutTransform"
6014: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6015: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6016: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6017: stepName = "helpers.FaceAt"
6018: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6019: stepName = "doc.CreateReference"
6020: reference8 = doc.CreateReference(occurrence5, face7)
6021: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6022: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6023: stepName = "helpers.FaceAt"
6024: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6025: stepName = "doc.CreateReference"
6026: reference11 = doc.CreateReference(occurrence2, face10)
6027: stepName = "doc.Relations3d.AddPlanar"
6028: array115 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6029: array116 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6030: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array115, array116)
6031: stepName = "relation12.FixedOffset"
6032: relation12.FixedOffset = True
6033: stepName = "relation12.Offset"
6034: relation12.Offset = 0.0
6035: stepName = "relation12.NormalsAligned"
6036: relation12.NormalsAligned = True
6037: stepName = "helpers.CheckJoint"
6038: CheckJoint(relation12, "planar", 0.0, 0.0, True)
6039: stepName = "helpers.CheckAssembly"
6040: CheckAssembly(doc, 2, 2, 1)
            Case "A03b"
6042: stepName = "helpers.Dependency"
6043: filename1 = Dependency("P01a")
6044: stepName = "doc.Occurrences.AddByFilename"
6045: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6046: stepName = "helpers.ClearInitialRelations"
6047: ClearInitialRelations(occurrence2)
6048: stepName = "occurrence2.PutTransform"
6049: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6050: stepName = "doc.Relations3d.AddGround"
6051: ground3 = doc.Relations3d.AddGround(occurrence2)
6052: stepName = "helpers.Dependency"
6053: filename4 = Dependency("P02a")
6054: stepName = "doc.Occurrences.AddByFilename"
6055: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6056: stepName = "helpers.ClearInitialRelations"
6057: ClearInitialRelations(occurrence5)
6058: stepName = "occurrence5.PutTransform"
6059: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6060: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6061: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6062: stepName = "helpers.FaceAt"
6063: face7 = FaceAt(componentmodel6, 0.025, 0.0, 0.0, 0, 0, -1)
6064: stepName = "doc.CreateReference"
6065: reference8 = doc.CreateReference(occurrence5, face7)
6066: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6067: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6068: stepName = "helpers.FaceAt"
6069: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.0, 0, 0, -1)
6070: stepName = "doc.CreateReference"
6071: reference11 = doc.CreateReference(occurrence2, face10)
6072: stepName = "doc.Relations3d.AddPlanar"
6073: array117 = TypedArray("Double", New Object() {0.025, 0.0, 0.0})
6074: array118 = TypedArray("Double", New Object() {0.0, 0.0, 0.0})
6075: relation12 = doc.Relations3d.AddPlanar(reference8, reference11, True, array117, array118)
6076: stepName = "relation12.FixedOffset"
6077: relation12.FixedOffset = True
6078: stepName = "relation12.Offset"
6079: relation12.Offset = 0.005
6080: stepName = "relation12.NormalsAligned"
6081: relation12.NormalsAligned = True
6082: stepName = "helpers.CheckJoint"
6083: CheckJoint(relation12, "planar", 0.005, 0.0, True)
6084: stepName = "helpers.CheckAssembly"
6085: CheckAssembly(doc, 2, 2, 1)
            Case "A04a"
6087: stepName = "helpers.Dependency"
6088: filename1 = Dependency("P01a")
6089: stepName = "doc.Occurrences.AddByFilename"
6090: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6091: stepName = "helpers.ClearInitialRelations"
6092: ClearInitialRelations(occurrence2)
6093: stepName = "occurrence2.PutTransform"
6094: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6095: stepName = "doc.Relations3d.AddGround"
6096: ground3 = doc.Relations3d.AddGround(occurrence2)
6097: stepName = "helpers.Dependency"
6098: filename4 = Dependency("P02a")
6099: stepName = "doc.Occurrences.AddByFilename"
6100: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6101: stepName = "helpers.ClearInitialRelations"
6102: ClearInitialRelations(occurrence5)
6103: stepName = "occurrence5.PutTransform"
6104: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6105: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6106: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6107: stepName = "helpers.FaceAt"
6108: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6109: stepName = "doc.CreateReference"
6110: reference8 = doc.CreateReference(occurrence2, face7)
6111: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6112: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6113: stepName = "helpers.FaceAt"
6114: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6115: stepName = "doc.CreateReference"
6116: reference11 = doc.CreateReference(occurrence5, face10)
6117: stepName = "doc.Relations3d.AddAngular"
6118: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.5235987755982988, True, True, True)
6119: stepName = "helpers.CheckJoint"
6120: CheckJoint(relation12, "angular", 0.0, 0.5235987755982988, False)
6121: stepName = "helpers.CheckAssembly"
6122: CheckAssembly(doc, 2, 2, 1)
            Case "A04b"
6124: stepName = "helpers.Dependency"
6125: filename1 = Dependency("P01a")
6126: stepName = "doc.Occurrences.AddByFilename"
6127: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6128: stepName = "helpers.ClearInitialRelations"
6129: ClearInitialRelations(occurrence2)
6130: stepName = "occurrence2.PutTransform"
6131: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6132: stepName = "doc.Relations3d.AddGround"
6133: ground3 = doc.Relations3d.AddGround(occurrence2)
6134: stepName = "helpers.Dependency"
6135: filename4 = Dependency("P02a")
6136: stepName = "doc.Occurrences.AddByFilename"
6137: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6138: stepName = "helpers.ClearInitialRelations"
6139: ClearInitialRelations(occurrence5)
6140: stepName = "occurrence5.PutTransform"
6141: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6142: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6143: componentmodel6 = occurrence2.OccurrenceDocument.Models.Item(1)
6144: stepName = "helpers.FaceAt"
6145: face7 = FaceAt(componentmodel6, 0.0, 0.0, 0.01, 0, 0, 1)
6146: stepName = "doc.CreateReference"
6147: reference8 = doc.CreateReference(occurrence2, face7)
6148: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6149: componentmodel9 = occurrence5.OccurrenceDocument.Models.Item(1)
6150: stepName = "helpers.FaceAt"
6151: face10 = FaceAt(componentmodel9, 0.025, 0.0, 0.04, 0, 0, 1)
6152: stepName = "doc.CreateReference"
6153: reference11 = doc.CreateReference(occurrence5, face10)
6154: stepName = "doc.Relations3d.AddAngular"
6155: relation12 = doc.Relations3d.AddAngular(reference8, reference11, False, False, occurrence2, occurrence5, 0.7853981633974483, True, True, True)
6156: stepName = "helpers.CheckJoint"
6157: CheckJoint(relation12, "angular", 0.0, 0.7853981633974483, False)
6158: stepName = "helpers.CheckAssembly"
6159: CheckAssembly(doc, 2, 2, 1)
            Case "A05a"
6161: stepName = "helpers.Dependency"
6162: filename1 = Dependency("P03a")
6163: stepName = "doc.Occurrences.AddByFilename"
6164: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6165: stepName = "helpers.ClearInitialRelations"
6166: ClearInitialRelations(occurrence2)
6167: stepName = "occurrence2.PutTransform"
6168: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6169: stepName = "doc.Relations3d.AddGround"
6170: ground3 = doc.Relations3d.AddGround(occurrence2)
6171: stepName = "helpers.Dependency"
6172: filename4 = Dependency("P16a")
6173: stepName = "doc.Occurrences.AddByFilename"
6174: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6175: stepName = "helpers.ClearInitialRelations"
6176: ClearInitialRelations(occurrence5)
6177: stepName = "occurrence5.PutTransform"
6178: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6179: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6180: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6181: stepName = "helpers.CurvedEdgeAt"
6182: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6183: stepName = "doc.CreateReference"
6184: reference8 = doc.CreateReference(occurrence5, edge7)
6185: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6186: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6187: stepName = "helpers.CurvedEdgeAt"
6188: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6189: stepName = "doc.CreateReference"
6190: reference11 = doc.CreateReference(occurrence2, edge10)
6191: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6192: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6193: stepName = "helpers.FaceAt"
6194: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6195: stepName = "doc.CreateReference"
6196: reference14 = doc.CreateReference(occurrence5, face13)
6197: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6198: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6199: stepName = "helpers.FaceAt"
6200: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6201: stepName = "doc.CreateReference"
6202: reference17 = doc.CreateReference(occurrence2, face16)
6203: stepName = "doc.Relations3d.AddAxial"
6204: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6205: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6206: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6207: stepName = "helpers.FaceAt"
6208: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6209: stepName = "doc.CreateReference"
6210: reference21 = doc.CreateReference(occurrence5, face20)
6211: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6212: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6213: stepName = "helpers.FaceAt"
6214: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6215: stepName = "doc.CreateReference"
6216: reference24 = doc.CreateReference(occurrence2, face23)
6217: stepName = "doc.Relations3d.AddPlanar"
6218: array119 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6219: array120 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6220: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array119, array120)
6221: stepName = "relation25.FixedOffset"
6222: relation25.FixedOffset = True
6223: stepName = "relation25.Offset"
6224: relation25.Offset = 0.0
6225: stepName = "relation25.NormalsAligned"
6226: relation25.NormalsAligned = False
6227: stepName = "helpers.CheckJoint"
6228: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6229: stepName = "helpers.CheckJoint"
6230: CheckJoint(relation25, "planar", 0.0, 0.0, False)
6231: stepName = "helpers.CheckAssembly"
6232: CheckAssembly(doc, 2, 3, 2)
            Case "A05b"
6234: stepName = "helpers.Dependency"
6235: filename1 = Dependency("P03a")
6236: stepName = "doc.Occurrences.AddByFilename"
6237: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6238: stepName = "helpers.ClearInitialRelations"
6239: ClearInitialRelations(occurrence2)
6240: stepName = "occurrence2.PutTransform"
6241: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6242: stepName = "doc.Relations3d.AddGround"
6243: ground3 = doc.Relations3d.AddGround(occurrence2)
6244: stepName = "helpers.Dependency"
6245: filename4 = Dependency("P16a")
6246: stepName = "doc.Occurrences.AddByFilename"
6247: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6248: stepName = "helpers.ClearInitialRelations"
6249: ClearInitialRelations(occurrence5)
6250: stepName = "occurrence5.PutTransform"
6251: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6252: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6253: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6254: stepName = "helpers.CurvedEdgeAt"
6255: edge7 = CurvedEdgeAt(componentmodel6, 0.0025, 0.0, 0.0, 0, 1, 0)
6256: stepName = "doc.CreateReference"
6257: reference8 = doc.CreateReference(occurrence5, edge7)
6258: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6259: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6260: stepName = "helpers.CurvedEdgeAt"
6261: edge10 = CurvedEdgeAt(componentmodel9, 0.0025, 0.0, 0.01, 0, 1, 0)
6262: stepName = "doc.CreateReference"
6263: reference11 = doc.CreateReference(occurrence2, edge10)
6264: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6265: componentmodel12 = occurrence5.OccurrenceDocument.Models.Item(1)
6266: stepName = "helpers.FaceAt"
6267: face13 = FaceAt(componentmodel12, 0.0025, 0.0, 0.0, 1, 0, 0)
6268: stepName = "doc.CreateReference"
6269: reference14 = doc.CreateReference(occurrence5, face13)
6270: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6271: componentmodel15 = occurrence2.OccurrenceDocument.Models.Item(1)
6272: stepName = "helpers.FaceAt"
6273: face16 = FaceAt(componentmodel15, 0.0025, 0.0, 0.01, -1, 0, 0)
6274: stepName = "doc.CreateReference"
6275: reference17 = doc.CreateReference(occurrence2, face16)
6276: stepName = "doc.Relations3d.AddAxial"
6277: axial18 = doc.Relations3d.AddAxial(reference14, reference17, False)
6278: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6279: componentmodel19 = occurrence5.OccurrenceDocument.Models.Item(1)
6280: stepName = "helpers.FaceAt"
6281: face20 = FaceAt(componentmodel19, 0.0025, 0.0, 0.0, 0, 0, -1)
6282: stepName = "doc.CreateReference"
6283: reference21 = doc.CreateReference(occurrence5, face20)
6284: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6285: componentmodel22 = occurrence2.OccurrenceDocument.Models.Item(1)
6286: stepName = "helpers.FaceAt"
6287: face23 = FaceAt(componentmodel22, 0.0025, 0.0, 0.01, 0, 0, 1)
6288: stepName = "doc.CreateReference"
6289: reference24 = doc.CreateReference(occurrence2, face23)
6290: stepName = "doc.Relations3d.AddPlanar"
6291: array121 = TypedArray("Double", New Object() {0.0025, 0.0, 0.0})
6292: array122 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6293: relation25 = doc.Relations3d.AddPlanar(reference21, reference24, False, array121, array122)
6294: stepName = "relation25.FixedOffset"
6295: relation25.FixedOffset = True
6296: stepName = "relation25.Offset"
6297: relation25.Offset = 0.002
6298: stepName = "relation25.NormalsAligned"
6299: relation25.NormalsAligned = False
6300: stepName = "helpers.CheckJoint"
6301: CheckJoint(axial18, "axial", 0.0, 0.0, False)
6302: stepName = "helpers.CheckJoint"
6303: CheckJoint(relation25, "planar", 0.002, 0.0, False)
6304: stepName = "helpers.CheckAssembly"
6305: CheckAssembly(doc, 2, 3, 2)
            Case "A06a"
6307: stepName = "helpers.Dependency"
6308: filename1 = Dependency("P01a")
6309: stepName = "doc.Occurrences.AddByFilename"
6310: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6311: stepName = "helpers.ClearInitialRelations"
6312: ClearInitialRelations(occurrence2)
6313: stepName = "occurrence2.PutTransform"
6314: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6315: stepName = "doc.Relations3d.AddGround"
6316: ground3 = doc.Relations3d.AddGround(occurrence2)
6317: stepName = "helpers.Dependency"
6318: filename4 = Dependency("P16a")
6319: stepName = "doc.Occurrences.AddByFilename"
6320: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6321: stepName = "helpers.ClearInitialRelations"
6322: ClearInitialRelations(occurrence5)
6323: stepName = "occurrence5.PutTransform"
6324: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6325: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6326: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6327: stepName = "helpers.FaceAt"
6328: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6329: stepName = "doc.CreateReference"
6330: reference8 = doc.CreateReference(occurrence5, face7)
6331: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6332: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6333: stepName = "helpers.FaceAt"
6334: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6335: stepName = "doc.CreateReference"
6336: reference11 = doc.CreateReference(occurrence2, face10)
6337: stepName = "doc.Relations3d.AddTangent"
6338: array123 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6339: array124 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6340: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array123, array124, 0.0, True)
6341: stepName = "helpers.CheckJoint"
6342: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6343: stepName = "helpers.CheckAssembly"
6344: CheckAssembly(doc, 2, 2, 1)
            Case "A06b"
6346: stepName = "helpers.Dependency"
6347: filename1 = Dependency("P01a")
6348: stepName = "doc.Occurrences.AddByFilename"
6349: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6350: stepName = "helpers.ClearInitialRelations"
6351: ClearInitialRelations(occurrence2)
6352: stepName = "occurrence2.PutTransform"
6353: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6354: stepName = "doc.Relations3d.AddGround"
6355: ground3 = doc.Relations3d.AddGround(occurrence2)
6356: stepName = "helpers.Dependency"
6357: filename4 = Dependency("P16a")
6358: stepName = "doc.Occurrences.AddByFilename"
6359: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6360: stepName = "helpers.ClearInitialRelations"
6361: ClearInitialRelations(occurrence5)
6362: stepName = "occurrence5.PutTransform"
6363: occurrence5.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6364: stepName = "occurrence5.OccurrenceDocument.Models.Item"
6365: componentmodel6 = occurrence5.OccurrenceDocument.Models.Item(1)
6366: stepName = "helpers.FaceAt"
6367: face7 = FaceAt(componentmodel6, 0.0025, 0.0, 0.01, 1, 0, 0)
6368: stepName = "doc.CreateReference"
6369: reference8 = doc.CreateReference(occurrence5, face7)
6370: stepName = "occurrence2.OccurrenceDocument.Models.Item"
6371: componentmodel9 = occurrence2.OccurrenceDocument.Models.Item(1)
6372: stepName = "helpers.FaceAt"
6373: face10 = FaceAt(componentmodel9, 0.0, 0.0, 0.01, 0, 0, 1)
6374: stepName = "doc.CreateReference"
6375: reference11 = doc.CreateReference(occurrence2, face10)
6376: stepName = "doc.Relations3d.AddTangent"
6377: array125 = TypedArray("Double", New Object() {0.0025, 0.0, 0.01})
6378: array126 = TypedArray("Double", New Object() {0.0, 0.0, 0.01})
6379: relation12 = doc.Relations3d.AddTangent(reference8, reference11, array125, array126, 0.0, False)
6380: stepName = "helpers.CheckJoint"
6381: CheckJoint(relation12, "tangent", 0.0, 0.0, False)
6382: stepName = "helpers.CheckAssembly"
6383: CheckAssembly(doc, 2, 2, 1)
            Case "A07a"
6385: stepName = "helpers.Dependency"
6386: filename1 = Dependency("P01a")
6387: stepName = "doc.Occurrences.AddByFilename"
6388: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6389: stepName = "helpers.ClearInitialRelations"
6390: ClearInitialRelations(occurrence2)
6391: stepName = "occurrence2.PutTransform"
6392: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6393: stepName = "doc.Relations3d.AddGround"
6394: ground3 = doc.Relations3d.AddGround(occurrence2)
6395: stepName = "helpers.Dependency"
6396: filename4 = Dependency("P02a")
6397: stepName = "doc.Occurrences.AddByFilename"
6398: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6399: stepName = "helpers.ClearInitialRelations"
6400: ClearInitialRelations(occurrence5)
6401: stepName = "occurrence5.PutTransform"
6402: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6403: stepName = "helpers.CheckAssembly"
6404: CheckAssembly(doc, 2, 1, 0)
            Case "A07b"
6406: stepName = "helpers.Dependency"
6407: filename1 = Dependency("P01a")
6408: stepName = "doc.Occurrences.AddByFilename"
6409: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6410: stepName = "helpers.ClearInitialRelations"
6411: ClearInitialRelations(occurrence2)
6412: stepName = "occurrence2.PutTransform"
6413: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6414: stepName = "doc.Relations3d.AddGround"
6415: ground3 = doc.Relations3d.AddGround(occurrence2)
6416: stepName = "helpers.Dependency"
6417: filename4 = Dependency("P02a")
6418: stepName = "doc.Occurrences.AddByFilename"
6419: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6420: stepName = "helpers.ClearInitialRelations"
6421: ClearInitialRelations(occurrence5)
6422: stepName = "occurrence5.PutTransform"
6423: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6424: stepName = "helpers.CheckAssembly"
6425: CheckAssembly(doc, 2, 1, 0)
            Case "A08a"
6427: stepName = "helpers.Dependency"
6428: filename1 = Dependency("P01a")
6429: stepName = "doc.Occurrences.AddByFilename"
6430: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6431: stepName = "helpers.ClearInitialRelations"
6432: ClearInitialRelations(occurrence2)
6433: stepName = "occurrence2.PutTransform"
6434: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6435: stepName = "doc.Relations3d.AddGround"
6436: ground3 = doc.Relations3d.AddGround(occurrence2)
6437: stepName = "helpers.Dependency"
6438: filename4 = Dependency("P02a")
6439: stepName = "doc.Occurrences.AddByFilename"
6440: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6441: stepName = "helpers.ClearInitialRelations"
6442: ClearInitialRelations(occurrence5)
6443: stepName = "occurrence5.PutTransform"
6444: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6445: stepName = "helpers.AssemblyState"
6446: array127 = TypedArray("Occurrence", New Object() {occurrence5})
6447: AssemblyState(doc, array127, "second", "master", True)
6448: stepName = "helpers.CheckAssembly"
6449: CheckAssembly(doc, 2, 1, 0)
            Case "A08b"
6451: stepName = "helpers.Dependency"
6452: filename1 = Dependency("P01a")
6453: stepName = "doc.Occurrences.AddByFilename"
6454: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6455: stepName = "helpers.ClearInitialRelations"
6456: ClearInitialRelations(occurrence2)
6457: stepName = "occurrence2.PutTransform"
6458: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6459: stepName = "doc.Relations3d.AddGround"
6460: ground3 = doc.Relations3d.AddGround(occurrence2)
6461: stepName = "helpers.Dependency"
6462: filename4 = Dependency("P02a")
6463: stepName = "doc.Occurrences.AddByFilename"
6464: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6465: stepName = "helpers.ClearInitialRelations"
6466: ClearInitialRelations(occurrence5)
6467: stepName = "occurrence5.PutTransform"
6468: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6469: stepName = "helpers.AssemblyState"
6470: array128 = TypedArray("Occurrence", New Object() {occurrence5})
6471: AssemblyState(doc, array128, "second", "second", True)
6472: stepName = "helpers.CheckAssembly"
6473: CheckAssembly(doc, 1, 1, 0)
            Case "A09a"
6475: stepName = "helpers.Dependency"
6476: filename1 = Dependency("P01a")
6477: stepName = "doc.Occurrences.AddByFilename"
6478: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6479: stepName = "helpers.ClearInitialRelations"
6480: ClearInitialRelations(occurrence2)
6481: stepName = "occurrence2.PutTransform"
6482: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6483: stepName = "doc.Relations3d.AddGround"
6484: ground3 = doc.Relations3d.AddGround(occurrence2)
6485: stepName = "helpers.Dependency"
6486: filename4 = Dependency("P02a")
6487: stepName = "doc.Occurrences.AddByFilename"
6488: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6489: stepName = "helpers.ClearInitialRelations"
6490: ClearInitialRelations(occurrence5)
6491: stepName = "occurrence5.PutTransform"
6492: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6493: stepName = "helpers.AssemblyState"
6494: array129 = TypedArray("Occurrence", New Object() {occurrence5})
6495: AssemblyState(doc, array129, "View1", "Default", False)
6496: stepName = "helpers.CheckAssembly"
6497: CheckAssembly(doc, 2, 1, 0)
            Case "A09b"
6499: stepName = "helpers.Dependency"
6500: filename1 = Dependency("P01a")
6501: stepName = "doc.Occurrences.AddByFilename"
6502: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6503: stepName = "helpers.ClearInitialRelations"
6504: ClearInitialRelations(occurrence2)
6505: stepName = "occurrence2.PutTransform"
6506: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6507: stepName = "doc.Relations3d.AddGround"
6508: ground3 = doc.Relations3d.AddGround(occurrence2)
6509: stepName = "helpers.Dependency"
6510: filename4 = Dependency("P02a")
6511: stepName = "doc.Occurrences.AddByFilename"
6512: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6513: stepName = "helpers.ClearInitialRelations"
6514: ClearInitialRelations(occurrence5)
6515: stepName = "occurrence5.PutTransform"
6516: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6517: stepName = "helpers.AssemblyState"
6518: array130 = TypedArray("Occurrence", New Object() {occurrence5})
6519: AssemblyState(doc, array130, "View1", "View1", False)
6520: stepName = "helpers.CheckAssembly"
6521: CheckAssembly(doc, 2, 1, 0)
            Case "A10a"
6523: stepName = "helpers.Dependency"
6524: filename1 = Dependency("P01a")
6525: stepName = "doc.Occurrences.AddByFilename"
6526: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6527: stepName = "helpers.ClearInitialRelations"
6528: ClearInitialRelations(occurrence2)
6529: stepName = "occurrence2.PutTransform"
6530: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6531: stepName = "doc.Relations3d.AddGround"
6532: ground3 = doc.Relations3d.AddGround(occurrence2)
6533: stepName = "helpers.Dependency"
6534: filename4 = Dependency("P02a")
6535: stepName = "doc.Occurrences.AddByFilename"
6536: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6537: stepName = "helpers.ClearInitialRelations"
6538: ClearInitialRelations(occurrence5)
6539: stepName = "occurrence5.PutTransform"
6540: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6541: stepName = "helpers.ApplyAppearance"
6542: ApplyAppearance(doc, occurrence2, "blue", "occurrence")
6543: stepName = "helpers.CheckAssembly"
6544: CheckAssembly(doc, 2, 1, 0)
            Case "A10b"
6546: stepName = "helpers.Dependency"
6547: filename1 = Dependency("P01a")
6548: stepName = "doc.Occurrences.AddByFilename"
6549: occurrence2 = doc.Occurrences.AddByFilename(filename1)
6550: stepName = "helpers.ClearInitialRelations"
6551: ClearInitialRelations(occurrence2)
6552: stepName = "occurrence2.PutTransform"
6553: occurrence2.PutTransform(0.0, 0.0, 0.0, 0, 0, 0)
6554: stepName = "doc.Relations3d.AddGround"
6555: ground3 = doc.Relations3d.AddGround(occurrence2)
6556: stepName = "helpers.Dependency"
6557: filename4 = Dependency("P02a")
6558: stepName = "doc.Occurrences.AddByFilename"
6559: occurrence5 = doc.Occurrences.AddByFilename(filename4)
6560: stepName = "helpers.ClearInitialRelations"
6561: ClearInitialRelations(occurrence5)
6562: stepName = "occurrence5.PutTransform"
6563: occurrence5.PutTransform(0.07, 0.0, 0.0, 0, 0, 0)
6564: stepName = "helpers.ApplyAppearance"
6565: ApplyAppearance(doc, occurrence2, "green", "occurrence")
6566: stepName = "helpers.CheckAssembly"
6567: CheckAssembly(doc, 2, 1, 0)
            Case "X01a"
6569: stepName = "helpers.BasePlane"
6570: plane1 = BasePlane(doc, "XY")
6571: stepName = "doc.ProfileSets.Add"
6572: ps2 = doc.ProfileSets.Add()
6573: stepName = "ps2.Profiles.Add"
6574: profile3 = ps2.Profiles.Add(plane1)
6575: stepName = "profile3.Lines2d.AddBy2Points"
6576: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
6577: stepName = "profile3.Lines2d.AddBy2Points"
6578: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
6579: stepName = "profile3.Lines2d.AddBy2Points"
6580: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
6581: stepName = "profile3.Lines2d.AddBy2Points"
6582: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6583: stepName = "profile3.Relations2d.AddKeypoint"
6584: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6585: stepName = "profile3.Relations2d.AddKeypoint"
6586: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6587: stepName = "profile3.Relations2d.AddKeypoint"
6588: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6589: stepName = "profile3.Relations2d.AddKeypoint"
6590: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6591: stepName = "profile3.Relations2d.AddFix"
6592: profile3.Relations2d.AddFix(line4)
6593: stepName = "profile3.Relations2d.AddFix"
6594: profile3.Relations2d.AddFix(line6)
6595: stepName = "profile3.Dimensions.Constraint"
6596: profile3.Dimensions.Constraint = False
6597: stepName = "profile3.Dimensions.AddLength"
6598: dimension8 = profile3.Dimensions.AddLength(line4)
6599: stepName = "profile3.Dimensions.AddLength"
6600: dimension9 = profile3.Dimensions.AddLength(line5)
6601: stepName = "profile3.Lines2d.AddBy2Points"
6602: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
6603: stepName = "profile3.Lines2d.AddBy2Points"
6604: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
6605: stepName = "profile3.Lines2d.AddBy2Points"
6606: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
6607: stepName = "profile3.Lines2d.AddBy2Points"
6608: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
6609: stepName = "profile3.Relations2d.AddKeypoint"
6610: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
6611: stepName = "profile3.Relations2d.AddKeypoint"
6612: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
6613: stepName = "profile3.Relations2d.AddKeypoint"
6614: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
6615: stepName = "profile3.Relations2d.AddKeypoint"
6616: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
6617: stepName = "profile3.Relations2d.AddFix"
6618: profile3.Relations2d.AddFix(line10)
6619: stepName = "profile3.Relations2d.AddFix"
6620: profile3.Relations2d.AddFix(line12)
6621: stepName = "profile3.Dimensions.Constraint"
6622: profile3.Dimensions.Constraint = False
6623: stepName = "profile3.Dimensions.AddLength"
6624: dimension14 = profile3.Dimensions.AddLength(line10)
6625: stepName = "profile3.Dimensions.AddLength"
6626: dimension15 = profile3.Dimensions.AddLength(line11)
6627: stepName = "profile3.End"
6628: validation16 = profile3.[End](1)
6629: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
6630: stepName = "profile3.Visible"
6631: profile3.Visible = False
6632: stepName = "helpers.BodyVolume"
6633: volume17 = BodyVolume(doc)
6634: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6635: array131 = TypedArray("Profile", New Object() {profile3})
6636: model = doc.Models.AddFiniteExtrudedProtrusion(1, array131, PlaneSide(plane1, 2, 2), 0.005)
6637: stepName = "helpers.CheckFeature"
6638: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6639: stepName = "model.ExtrudedProtrusions.Item"
6640: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X01b"
6642: stepName = "helpers.BasePlane"
6643: plane1 = BasePlane(doc, "XY")
6644: stepName = "doc.ProfileSets.Add"
6645: ps2 = doc.ProfileSets.Add()
6646: stepName = "ps2.Profiles.Add"
6647: profile3 = ps2.Profiles.Add(plane1)
6648: stepName = "profile3.Lines2d.AddBy2Points"
6649: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
6650: stepName = "profile3.Lines2d.AddBy2Points"
6651: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1))
6652: stepName = "profile3.Lines2d.AddBy2Points"
6653: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.01, 0.0, 0), Coordinate(profile3, 0.02, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1))
6654: stepName = "profile3.Lines2d.AddBy2Points"
6655: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.01, 0.0, 0), Coordinate(profile3, 0.0, 0.01, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
6656: stepName = "profile3.Relations2d.AddKeypoint"
6657: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6658: stepName = "profile3.Relations2d.AddKeypoint"
6659: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6660: stepName = "profile3.Relations2d.AddKeypoint"
6661: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6662: stepName = "profile3.Relations2d.AddKeypoint"
6663: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6664: stepName = "profile3.Relations2d.AddFix"
6665: profile3.Relations2d.AddFix(line4)
6666: stepName = "profile3.Relations2d.AddFix"
6667: profile3.Relations2d.AddFix(line6)
6668: stepName = "profile3.Dimensions.Constraint"
6669: profile3.Dimensions.Constraint = False
6670: stepName = "profile3.Dimensions.AddLength"
6671: dimension8 = profile3.Dimensions.AddLength(line4)
6672: stepName = "profile3.Dimensions.AddLength"
6673: dimension9 = profile3.Dimensions.AddLength(line5)
6674: stepName = "profile3.Lines2d.AddBy2Points"
6675: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1))
6676: stepName = "profile3.Lines2d.AddBy2Points"
6677: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.0, 0.0, 0), Coordinate(profile3, 0.05, 0.0, 0.0, 1), Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1))
6678: stepName = "profile3.Lines2d.AddBy2Points"
6679: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.05, 0.01, 0.0, 0), Coordinate(profile3, 0.05, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1))
6680: stepName = "profile3.Lines2d.AddBy2Points"
6681: line13 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.01, 0.0, 0), Coordinate(profile3, 0.03, 0.01, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
6682: stepName = "profile3.Relations2d.AddKeypoint"
6683: profile3.Relations2d.AddKeypoint(line10, 1, line11, 0)
6684: stepName = "profile3.Relations2d.AddKeypoint"
6685: profile3.Relations2d.AddKeypoint(line11, 1, line12, 0)
6686: stepName = "profile3.Relations2d.AddKeypoint"
6687: profile3.Relations2d.AddKeypoint(line12, 1, line13, 0)
6688: stepName = "profile3.Relations2d.AddKeypoint"
6689: profile3.Relations2d.AddKeypoint(line13, 1, line10, 0)
6690: stepName = "profile3.Relations2d.AddFix"
6691: profile3.Relations2d.AddFix(line10)
6692: stepName = "profile3.Relations2d.AddFix"
6693: profile3.Relations2d.AddFix(line12)
6694: stepName = "profile3.Dimensions.Constraint"
6695: profile3.Dimensions.Constraint = False
6696: stepName = "profile3.Dimensions.AddLength"
6697: dimension14 = profile3.Dimensions.AddLength(line10)
6698: stepName = "profile3.Dimensions.AddLength"
6699: dimension15 = profile3.Dimensions.AddLength(line11)
6700: stepName = "profile3.End"
6701: validation16 = profile3.[End](1)
6702: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
6703: stepName = "profile3.Visible"
6704: profile3.Visible = False
6705: stepName = "helpers.BodyVolume"
6706: volume17 = BodyVolume(doc)
6707: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6708: array132 = TypedArray("Profile", New Object() {profile3})
6709: model = doc.Models.AddFiniteExtrudedProtrusion(1, array132, PlaneSide(plane1, 2, 2), 0.005)
6710: stepName = "helpers.CheckFeature"
6711: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6712: stepName = "model.ExtrudedProtrusions.Item"
6713: feature18 = model.ExtrudedProtrusions.Item(1)
            Case "X02a"
6715: stepName = "helpers.BasePlane"
6716: plane1 = BasePlane(doc, "XY")
6717: stepName = "doc.ProfileSets.Add"
6718: ps2 = doc.ProfileSets.Add()
6719: stepName = "ps2.Profiles.Add"
6720: profile3 = ps2.Profiles.Add(plane1)
6721: stepName = "profile3.Lines2d.AddBy2Points"
6722: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1))
6723: stepName = "profile3.Lines2d.AddBy2Points"
6724: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, -0.015, 0.0, 0), Coordinate(profile3, 0.02, -0.015, 0.0, 1), Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1))
6725: stepName = "profile3.Lines2d.AddBy2Points"
6726: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.015, 0.0, 0), Coordinate(profile3, 0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1))
6727: stepName = "profile3.Lines2d.AddBy2Points"
6728: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.02, 0.015, 0.0, 0), Coordinate(profile3, -0.02, 0.015, 0.0, 1), Coordinate(profile3, -0.02, -0.015, 0.0, 0), Coordinate(profile3, -0.02, -0.015, 0.0, 1))
6729: stepName = "profile3.Relations2d.AddKeypoint"
6730: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6731: stepName = "profile3.Relations2d.AddKeypoint"
6732: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6733: stepName = "profile3.Relations2d.AddKeypoint"
6734: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6735: stepName = "profile3.Relations2d.AddKeypoint"
6736: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6737: stepName = "profile3.Relations2d.AddFix"
6738: profile3.Relations2d.AddFix(line4)
6739: stepName = "profile3.Relations2d.AddFix"
6740: profile3.Relations2d.AddFix(line6)
6741: stepName = "profile3.Dimensions.Constraint"
6742: profile3.Dimensions.Constraint = False
6743: stepName = "profile3.Dimensions.AddLength"
6744: dimension8 = profile3.Dimensions.AddLength(line4)
6745: stepName = "profile3.Dimensions.AddLength"
6746: dimension9 = profile3.Dimensions.AddLength(line5)
6747: stepName = "profile3.Circles2d.AddByCenterRadius"
6748: circle10 = profile3.Circles2d.AddByCenterRadius(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), 0.005)
6749: stepName = "profile3.Relations2d.AddFix"
6750: profile3.Relations2d.AddFix(circle10)
6751: stepName = "profile3.Dimensions.Constraint"
6752: profile3.Dimensions.Constraint = False
6753: stepName = "profile3.Dimensions.AddCircularDiameter"
6754: dimension11 = profile3.Dimensions.AddCircularDiameter(circle10)
6755: stepName = "profile3.End"
6756: validation12 = profile3.[End](1)
6757: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
6758: stepName = "profile3.Visible"
6759: profile3.Visible = False
6760: stepName = "helpers.BodyVolume"
6761: volume13 = BodyVolume(doc)
6762: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6763: array133 = TypedArray("Profile", New Object() {profile3})
6764: model = doc.Models.AddFiniteExtrudedProtrusion(1, array133, PlaneSide(plane1, 2, 2), 0.005)
6765: stepName = "helpers.CheckFeature"
6766: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6767: stepName = "model.ExtrudedProtrusions.Item"
6768: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X06a"
6770: stepName = "helpers.BasePlane"
6771: plane1 = BasePlane(doc, "XY")
6772: stepName = "doc.ProfileSets.Add"
6773: ps2 = doc.ProfileSets.Add()
6774: stepName = "ps2.Profiles.Add"
6775: profile3 = ps2.Profiles.Add(plane1)
6776: stepName = "profile3.Lines2d.AddBy2Points"
6777: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
6778: stepName = "profile3.Dimensions.Constraint"
6779: profile3.Dimensions.Constraint = False
6780: stepName = "profile3.Dimensions.AddLength"
6781: dimension5 = profile3.Dimensions.AddLength(line4)
6782: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6783: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
6784: stepName = "profile3.Dimensions.Constraint"
6785: profile3.Dimensions.Constraint = False
6786: stepName = "profile3.Dimensions.AddCircularDiameter"
6787: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
6788: stepName = "profile3.Relations2d.AddKeypoint"
6789: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
6790: stepName = "profile3.Relations2d.AddFix"
6791: profile3.Relations2d.AddFix(line4)
6792: stepName = "profile3.End"
6793: validation8 = profile3.[End](12)
6794: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
6795: stepName = "profile3.Visible"
6796: profile3.Visible = False
6797: stepName = "helpers.BodyVolume"
6798: volume9 = BodyVolume(doc)
6799: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6800: array134 = TypedArray("Profile", New Object() {profile3})
6801: model = doc.Models.AddFiniteExtrudedProtrusion(1, array134, PlaneSide(plane1, 2, 2), 0.005)
6802: stepName = "helpers.CheckFeature"
6803: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6804: stepName = "model.ExtrudedProtrusions.Item"
6805: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06b"
6807: stepName = "helpers.BasePlane"
6808: plane1 = BasePlane(doc, "XY")
6809: stepName = "doc.ProfileSets.Add"
6810: ps2 = doc.ProfileSets.Add()
6811: stepName = "ps2.Profiles.Add"
6812: profile3 = ps2.Profiles.Add(plane1)
6813: stepName = "profile3.Lines2d.AddBy2Points"
6814: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
6815: stepName = "profile3.Dimensions.Constraint"
6816: profile3.Dimensions.Constraint = False
6817: stepName = "profile3.Dimensions.AddLength"
6818: dimension5 = profile3.Dimensions.AddLength(line4)
6819: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6820: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.0, -0.0, 0.0, 0), Coordinate(profile3, -0.0, -0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
6821: stepName = "profile3.Dimensions.Constraint"
6822: profile3.Dimensions.Constraint = False
6823: stepName = "profile3.Dimensions.AddCircularDiameter"
6824: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
6825: stepName = "profile3.Relations2d.AddKeypoint"
6826: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
6827: stepName = "profile3.Relations2d.AddFix"
6828: profile3.Relations2d.AddFix(line4)
6829: stepName = "profile3.End"
6830: validation8 = profile3.[End](12)
6831: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
6832: stepName = "profile3.Visible"
6833: profile3.Visible = False
6834: stepName = "helpers.BodyVolume"
6835: volume9 = BodyVolume(doc)
6836: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6837: array135 = TypedArray("Profile", New Object() {profile3})
6838: model = doc.Models.AddFiniteExtrudedProtrusion(1, array135, PlaneSide(plane1, 2, 2), 0.005)
6839: stepName = "helpers.CheckFeature"
6840: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6841: stepName = "model.ExtrudedProtrusions.Item"
6842: feature10 = model.ExtrudedProtrusions.Item(1)
            Case "X06c"
6844: stepName = "helpers.BasePlane"
6845: plane1 = BasePlane(doc, "XY")
6846: stepName = "doc.ProfileSets.Add"
6847: ps2 = doc.ProfileSets.Add()
6848: stepName = "ps2.Profiles.Add"
6849: profile3 = ps2.Profiles.Add(plane1)
6850: stepName = "profile3.Lines2d.AddBy2Points"
6851: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1))
6852: stepName = "profile3.Dimensions.Constraint"
6853: profile3.Dimensions.Constraint = False
6854: stepName = "profile3.Dimensions.AddLength"
6855: dimension5 = profile3.Dimensions.AddLength(line4)
6856: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6857: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, -0.005, 0.0, 0), Coordinate(profile3, 0.01, -0.005, 0.0, 1), Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1))
6858: stepName = "profile3.Dimensions.Constraint"
6859: profile3.Dimensions.Constraint = False
6860: stepName = "profile3.Dimensions.AddCircularDiameter"
6861: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
6862: stepName = "profile3.Lines2d.AddBy2Points"
6863: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.005, 0.0, 0), Coordinate(profile3, 0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1))
6864: stepName = "profile3.Dimensions.Constraint"
6865: profile3.Dimensions.Constraint = False
6866: stepName = "profile3.Dimensions.AddLength"
6867: dimension9 = profile3.Dimensions.AddLength(line8)
6868: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6869: arc10 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.005, 0.0, 0), Coordinate(profile3, -0.01, 0.005, 0.0, 1), Coordinate(profile3, -0.01, -0.005, 0.0, 0), Coordinate(profile3, -0.01, -0.005, 0.0, 1))
6870: stepName = "profile3.Dimensions.Constraint"
6871: profile3.Dimensions.Constraint = False
6872: stepName = "profile3.Dimensions.AddCircularDiameter"
6873: dimension11 = profile3.Dimensions.AddCircularDiameter(arc10)
6874: stepName = "profile3.Relations2d.AddKeypoint"
6875: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
6876: stepName = "profile3.Relations2d.AddKeypoint"
6877: profile3.Relations2d.AddKeypoint(arc6, 2, line8, 0)
6878: stepName = "profile3.Relations2d.AddKeypoint"
6879: profile3.Relations2d.AddKeypoint(line8, 1, arc10, 1)
6880: stepName = "profile3.Relations2d.AddFix"
6881: profile3.Relations2d.AddFix(line4)
6882: stepName = "profile3.End"
6883: validation12 = profile3.[End](12)
6884: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
6885: stepName = "profile3.Visible"
6886: profile3.Visible = False
6887: stepName = "helpers.BodyVolume"
6888: volume13 = BodyVolume(doc)
6889: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6890: array136 = TypedArray("Profile", New Object() {profile3})
6891: model = doc.Models.AddFiniteExtrudedProtrusion(1, array136, PlaneSide(plane1, 2, 2), 0.005)
6892: stepName = "helpers.CheckFeature"
6893: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6894: stepName = "model.ExtrudedProtrusions.Item"
6895: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X07a"
6897: stepName = "helpers.BasePlane"
6898: plane1 = BasePlane(doc, "XY")
6899: stepName = "doc.ProfileSets.Add"
6900: ps2 = doc.ProfileSets.Add()
6901: stepName = "ps2.Profiles.Add"
6902: profile3 = ps2.Profiles.Add(plane1)
6903: stepName = "profile3.Lines2d.AddBy2Points"
6904: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
6905: stepName = "profile3.Lines2d.AddBy2Points"
6906: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
6907: stepName = "profile3.Lines2d.AddBy2Points"
6908: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
6909: stepName = "profile3.Lines2d.AddBy2Points"
6910: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
6911: stepName = "profile3.Relations2d.AddKeypoint"
6912: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
6913: stepName = "profile3.Relations2d.AddKeypoint"
6914: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
6915: stepName = "profile3.Relations2d.AddKeypoint"
6916: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
6917: stepName = "profile3.Relations2d.AddKeypoint"
6918: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
6919: stepName = "profile3.Relations2d.AddFix"
6920: profile3.Relations2d.AddFix(line4)
6921: stepName = "profile3.Relations2d.AddFix"
6922: profile3.Relations2d.AddFix(line6)
6923: stepName = "profile3.Dimensions.Constraint"
6924: profile3.Dimensions.Constraint = False
6925: stepName = "profile3.Dimensions.AddLength"
6926: dimension8 = profile3.Dimensions.AddLength(line4)
6927: stepName = "profile3.Dimensions.AddLength"
6928: dimension9 = profile3.Dimensions.AddLength(line5)
6929: stepName = "profile3.Lines2d.AddBy2Points"
6930: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
6931: stepName = "line10.Construction"
6932: line10.Construction = True
6933: stepName = "profile3.Relations2d.AddFix"
6934: profile3.Relations2d.AddFix(line10)
6935: stepName = "profile3.Lines2d.AddBy2Points"
6936: line11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
6937: stepName = "line11.Construction"
6938: line11.Construction = True
6939: stepName = "profile3.Relations2d.AddFix"
6940: profile3.Relations2d.AddFix(line11)
6941: stepName = "profile3.End"
6942: validation12 = profile3.[End](1)
6943: If CInt(validation12) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation12))
6944: stepName = "profile3.Visible"
6945: profile3.Visible = False
6946: stepName = "helpers.BodyVolume"
6947: volume13 = BodyVolume(doc)
6948: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
6949: array137 = TypedArray("Profile", New Object() {profile3})
6950: model = doc.Models.AddFiniteExtrudedProtrusion(1, array137, PlaneSide(plane1, 2, 2), 0.01)
6951: stepName = "helpers.CheckFeature"
6952: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
6953: stepName = "model.ExtrudedProtrusions.Item"
6954: feature14 = model.ExtrudedProtrusions.Item(1)
            Case "X08a"
6956: stepName = "helpers.BasePlane"
6957: plane1 = BasePlane(doc, "XY")
6958: stepName = "doc.ProfileSets.Add"
6959: ps2 = doc.ProfileSets.Add()
6960: stepName = "ps2.Profiles.Add"
6961: profile3 = ps2.Profiles.Add(plane1)
6962: stepName = "profile3.Lines2d.AddBy2Points"
6963: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
6964: stepName = "profile3.Dimensions.Constraint"
6965: profile3.Dimensions.Constraint = False
6966: stepName = "profile3.Dimensions.AddLength"
6967: dimension5 = profile3.Dimensions.AddLength(line4)
6968: stepName = "profile3.Lines2d.AddBy2Points"
6969: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1))
6970: stepName = "profile3.Dimensions.Constraint"
6971: profile3.Dimensions.Constraint = False
6972: stepName = "profile3.Dimensions.AddLength"
6973: dimension7 = profile3.Dimensions.AddLength(line6)
6974: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
6975: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.007, 0.012, 0.0, 0), Coordinate(profile3, 0.007, 0.012, 0.0, 1), Coordinate(profile3, 0.01, 0.012, 0.0, 0), Coordinate(profile3, 0.01, 0.012, 0.0, 1), Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1))
6976: stepName = "profile3.Dimensions.Constraint"
6977: profile3.Dimensions.Constraint = False
6978: stepName = "profile3.Dimensions.AddCircularDiameter"
6979: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
6980: stepName = "profile3.Lines2d.AddBy2Points"
6981: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.007, 0.015, 0.0, 0), Coordinate(profile3, 0.007, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
6982: stepName = "profile3.Dimensions.Constraint"
6983: profile3.Dimensions.Constraint = False
6984: stepName = "profile3.Dimensions.AddLength"
6985: dimension11 = profile3.Dimensions.AddLength(line10)
6986: stepName = "profile3.Lines2d.AddBy2Points"
6987: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
6988: stepName = "profile3.Dimensions.Constraint"
6989: profile3.Dimensions.Constraint = False
6990: stepName = "profile3.Dimensions.AddLength"
6991: dimension13 = profile3.Dimensions.AddLength(line12)
6992: stepName = "profile3.Relations2d.AddKeypoint"
6993: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
6994: stepName = "profile3.Relations2d.AddKeypoint"
6995: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
6996: stepName = "profile3.Relations2d.AddKeypoint"
6997: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
6998: stepName = "profile3.Relations2d.AddKeypoint"
6999: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
7000: stepName = "profile3.Relations2d.AddFix"
7001: profile3.Relations2d.AddFix(line4)
7002: stepName = "profile3.End"
7003: validation14 = profile3.[End](12)
7004: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
7005: stepName = "profile3.Visible"
7006: profile3.Visible = False
7007: stepName = "helpers.BodyVolume"
7008: volume15 = BodyVolume(doc)
7009: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7010: array138 = TypedArray("Profile", New Object() {profile3})
7011: model = doc.Models.AddFiniteExtrudedProtrusion(1, array138, PlaneSide(plane1, 2, 2), 0.01)
7012: stepName = "helpers.CheckFeature"
7013: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7014: stepName = "model.ExtrudedProtrusions.Item"
7015: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X08b"
7017: stepName = "helpers.BasePlane"
7018: plane1 = BasePlane(doc, "XY")
7019: stepName = "doc.ProfileSets.Add"
7020: ps2 = doc.ProfileSets.Add()
7021: stepName = "ps2.Profiles.Add"
7022: profile3 = ps2.Profiles.Add(plane1)
7023: stepName = "profile3.Lines2d.AddBy2Points"
7024: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7025: stepName = "profile3.Dimensions.Constraint"
7026: profile3.Dimensions.Constraint = False
7027: stepName = "profile3.Dimensions.AddLength"
7028: dimension5 = profile3.Dimensions.AddLength(line4)
7029: stepName = "profile3.Lines2d.AddBy2Points"
7030: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1))
7031: stepName = "profile3.Dimensions.Constraint"
7032: profile3.Dimensions.Constraint = False
7033: stepName = "profile3.Dimensions.AddLength"
7034: dimension7 = profile3.Dimensions.AddLength(line6)
7035: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7036: arc8 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.005, 0.01, 0.0, 0), Coordinate(profile3, 0.005, 0.01, 0.0, 1), Coordinate(profile3, 0.01, 0.01, 0.0, 0), Coordinate(profile3, 0.01, 0.01, 0.0, 1), Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1))
7037: stepName = "profile3.Dimensions.Constraint"
7038: profile3.Dimensions.Constraint = False
7039: stepName = "profile3.Dimensions.AddCircularDiameter"
7040: dimension9 = profile3.Dimensions.AddCircularDiameter(arc8)
7041: stepName = "profile3.Lines2d.AddBy2Points"
7042: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.015, 0.0, 0), Coordinate(profile3, 0.005, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7043: stepName = "profile3.Dimensions.Constraint"
7044: profile3.Dimensions.Constraint = False
7045: stepName = "profile3.Dimensions.AddLength"
7046: dimension11 = profile3.Dimensions.AddLength(line10)
7047: stepName = "profile3.Lines2d.AddBy2Points"
7048: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7049: stepName = "profile3.Dimensions.Constraint"
7050: profile3.Dimensions.Constraint = False
7051: stepName = "profile3.Dimensions.AddLength"
7052: dimension13 = profile3.Dimensions.AddLength(line12)
7053: stepName = "profile3.Relations2d.AddKeypoint"
7054: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
7055: stepName = "profile3.Relations2d.AddKeypoint"
7056: profile3.Relations2d.AddKeypoint(line6, 1, arc8, 1)
7057: stepName = "profile3.Relations2d.AddKeypoint"
7058: profile3.Relations2d.AddKeypoint(arc8, 2, line10, 0)
7059: stepName = "profile3.Relations2d.AddKeypoint"
7060: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
7061: stepName = "profile3.Relations2d.AddFix"
7062: profile3.Relations2d.AddFix(line4)
7063: stepName = "profile3.End"
7064: validation14 = profile3.[End](12)
7065: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
7066: stepName = "profile3.Visible"
7067: profile3.Visible = False
7068: stepName = "helpers.BodyVolume"
7069: volume15 = BodyVolume(doc)
7070: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7071: array139 = TypedArray("Profile", New Object() {profile3})
7072: model = doc.Models.AddFiniteExtrudedProtrusion(1, array139, PlaneSide(plane1, 2, 2), 0.01)
7073: stepName = "helpers.CheckFeature"
7074: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7075: stepName = "model.ExtrudedProtrusions.Item"
7076: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "X11a"
7078: stepName = "helpers.BasePlane"
7079: plane1 = BasePlane(doc, "XY")
7080: stepName = "doc.ProfileSets.Add"
7081: ps2 = doc.ProfileSets.Add()
7082: stepName = "ps2.Profiles.Add"
7083: profile3 = ps2.Profiles.Add(plane1)
7084: stepName = "profile3.Lines2d.AddBy2Points"
7085: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
7086: stepName = "profile3.Dimensions.Constraint"
7087: profile3.Dimensions.Constraint = False
7088: stepName = "profile3.Dimensions.AddLength"
7089: dimension5 = profile3.Dimensions.AddLength(line4)
7090: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7091: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
7092: stepName = "profile3.Dimensions.Constraint"
7093: profile3.Dimensions.Constraint = False
7094: stepName = "profile3.Dimensions.AddCircularDiameter"
7095: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
7096: stepName = "profile3.Relations2d.AddKeypoint"
7097: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
7098: stepName = "profile3.Relations2d.AddFix"
7099: profile3.Relations2d.AddFix(line4)
7100: stepName = "profile3.End"
7101: validation8 = profile3.[End](12)
7102: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7103: stepName = "profile3.Visible"
7104: profile3.Visible = False
7105: stepName = "helpers.BodyVolume"
7106: volume9 = BodyVolume(doc)
7107: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7108: array140 = TypedArray("Profile", New Object() {profile3})
7109: model = doc.Models.AddFiniteExtrudedProtrusion(1, array140, PlaneSide(plane1, 2, 2), 0.03)
7110: stepName = "helpers.CheckFeature"
7111: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7112: stepName = "model.ExtrudedProtrusions.Item"
7113: feature10 = model.ExtrudedProtrusions.Item(1)
7114: stepName = "helpers.BasePlane"
7115: plane11 = BasePlane(doc, "XZ")
7116: stepName = "doc.RefPlanes.AddParallelByDistance"
7117: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
7118: stepName = "doc.ProfileSets.Add"
7119: ps13 = doc.ProfileSets.Add()
7120: stepName = "ps13.Profiles.Add"
7121: profile14 = ps13.Profiles.Add(plane12)
7122: stepName = "profile14.Lines2d.AddBy2Points"
7123: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
7124: stepName = "profile14.Lines2d.AddBy2Points"
7125: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
7126: stepName = "profile14.Lines2d.AddBy2Points"
7127: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
7128: stepName = "profile14.Lines2d.AddBy2Points"
7129: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
7130: stepName = "profile14.Relations2d.AddKeypoint"
7131: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
7132: stepName = "profile14.Relations2d.AddKeypoint"
7133: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
7134: stepName = "profile14.Relations2d.AddKeypoint"
7135: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
7136: stepName = "profile14.Relations2d.AddKeypoint"
7137: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
7138: stepName = "profile14.Relations2d.AddFix"
7139: profile14.Relations2d.AddFix(line15)
7140: stepName = "profile14.Relations2d.AddFix"
7141: profile14.Relations2d.AddFix(line17)
7142: stepName = "profile14.Dimensions.Constraint"
7143: profile14.Dimensions.Constraint = False
7144: stepName = "profile14.Dimensions.AddLength"
7145: dimension19 = profile14.Dimensions.AddLength(line15)
7146: stepName = "profile14.Dimensions.AddLength"
7147: dimension20 = profile14.Dimensions.AddLength(line16)
7148: stepName = "profile14.End"
7149: validation21 = profile14.[End](12)
7150: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
7151: stepName = "profile14.Visible"
7152: profile14.Visible = False
7153: stepName = "helpers.FaceAt"
7154: face23 = FaceAt(model, 0.0, 0.01, 0.015, 0, 1, 0)
7155: stepName = "helpers.BodyVolume"
7156: volume24 = BodyVolume(doc)
7157: stepName = "model.ExtrudedProtrusions.AddFromTo"
7158: feature22 = model.ExtrudedProtrusions.AddFromTo(profile14, 1, plane12, face23)
7159: stepName = "helpers.CheckFeature"
7160: CheckFeature(doc, feature22, volume24, "add", "model.ExtrudedProtrusions.AddFromTo", False)
            Case "X11b"
7162: stepName = "helpers.BasePlane"
7163: plane1 = BasePlane(doc, "XY")
7164: stepName = "doc.ProfileSets.Add"
7165: ps2 = doc.ProfileSets.Add()
7166: stepName = "ps2.Profiles.Add"
7167: profile3 = ps2.Profiles.Add(plane1)
7168: stepName = "profile3.Lines2d.AddBy2Points"
7169: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1))
7170: stepName = "profile3.Dimensions.Constraint"
7171: profile3.Dimensions.Constraint = False
7172: stepName = "profile3.Dimensions.AddLength"
7173: dimension5 = profile3.Dimensions.AddLength(line4)
7174: stepName = "profile3.Arcs2d.AddByCenterStartEnd"
7175: arc6 = profile3.Arcs2d.AddByCenterStartEnd(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.01, 0.0, 0.0, 0), Coordinate(profile3, 0.01, 0.0, 0.0, 1), Coordinate(profile3, -0.01, 0.0, 0.0, 0), Coordinate(profile3, -0.01, 0.0, 0.0, 1))
7176: stepName = "profile3.Dimensions.Constraint"
7177: profile3.Dimensions.Constraint = False
7178: stepName = "profile3.Dimensions.AddCircularDiameter"
7179: dimension7 = profile3.Dimensions.AddCircularDiameter(arc6)
7180: stepName = "profile3.Relations2d.AddKeypoint"
7181: profile3.Relations2d.AddKeypoint(line4, 1, arc6, 1)
7182: stepName = "profile3.Relations2d.AddFix"
7183: profile3.Relations2d.AddFix(line4)
7184: stepName = "profile3.End"
7185: validation8 = profile3.[End](12)
7186: If CInt(validation8) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation8))
7187: stepName = "profile3.Visible"
7188: profile3.Visible = False
7189: stepName = "helpers.BodyVolume"
7190: volume9 = BodyVolume(doc)
7191: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7192: array141 = TypedArray("Profile", New Object() {profile3})
7193: model = doc.Models.AddFiniteExtrudedProtrusion(1, array141, PlaneSide(plane1, 2, 2), 0.03)
7194: stepName = "helpers.CheckFeature"
7195: CheckFeature(doc, model, volume9, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7196: stepName = "model.ExtrudedProtrusions.Item"
7197: feature10 = model.ExtrudedProtrusions.Item(1)
7198: stepName = "helpers.BasePlane"
7199: plane11 = BasePlane(doc, "XZ")
7200: stepName = "doc.RefPlanes.AddParallelByDistance"
7201: plane12 = doc.RefPlanes.AddParallelByDistance(plane11, 0.03, PlaneSide(plane11, 1, 2))
7202: stepName = "doc.ProfileSets.Add"
7203: ps13 = doc.ProfileSets.Add()
7204: stepName = "ps13.Profiles.Add"
7205: profile14 = ps13.Profiles.Add(plane12)
7206: stepName = "profile14.Lines2d.AddBy2Points"
7207: line15 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1))
7208: stepName = "profile14.Lines2d.AddBy2Points"
7209: line16 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.012, 0), Coordinate(profile14, 0.003, 0.03, 0.012, 1), Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1))
7210: stepName = "profile14.Lines2d.AddBy2Points"
7211: line17 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, 0.003, 0.03, 0.018, 0), Coordinate(profile14, 0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1))
7212: stepName = "profile14.Lines2d.AddBy2Points"
7213: line18 = profile14.Lines2d.AddBy2Points(Coordinate(profile14, -0.003, 0.03, 0.018, 0), Coordinate(profile14, -0.003, 0.03, 0.018, 1), Coordinate(profile14, -0.003, 0.03, 0.012, 0), Coordinate(profile14, -0.003, 0.03, 0.012, 1))
7214: stepName = "profile14.Relations2d.AddKeypoint"
7215: profile14.Relations2d.AddKeypoint(line15, 1, line16, 0)
7216: stepName = "profile14.Relations2d.AddKeypoint"
7217: profile14.Relations2d.AddKeypoint(line16, 1, line17, 0)
7218: stepName = "profile14.Relations2d.AddKeypoint"
7219: profile14.Relations2d.AddKeypoint(line17, 1, line18, 0)
7220: stepName = "profile14.Relations2d.AddKeypoint"
7221: profile14.Relations2d.AddKeypoint(line18, 1, line15, 0)
7222: stepName = "profile14.Relations2d.AddFix"
7223: profile14.Relations2d.AddFix(line15)
7224: stepName = "profile14.Relations2d.AddFix"
7225: profile14.Relations2d.AddFix(line17)
7226: stepName = "profile14.Dimensions.Constraint"
7227: profile14.Dimensions.Constraint = False
7228: stepName = "profile14.Dimensions.AddLength"
7229: dimension19 = profile14.Dimensions.AddLength(line15)
7230: stepName = "profile14.Dimensions.AddLength"
7231: dimension20 = profile14.Dimensions.AddLength(line16)
7232: stepName = "profile14.End"
7233: validation21 = profile14.[End](12)
7234: If CInt(validation21) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation21))
7235: stepName = "profile14.Visible"
7236: profile14.Visible = False
7237: stepName = "helpers.FaceAt"
7238: face23 = FaceAt(model, 0.0, 0.0, 0.015, 0, -1, 0)
7239: stepName = "helpers.BodyVolume"
7240: volume24 = BodyVolume(doc)
7241: stepName = "model.ExtrudedProtrusions.AddFromTo"
7242: feature22 = model.ExtrudedProtrusions.AddFromTo(profile14, 1, plane12, face23)
7243: stepName = "helpers.CheckFeature"
7244: CheckFeature(doc, feature22, volume24, "add", "model.ExtrudedProtrusions.AddFromTo", False)
            Case "X12a"
7246: stepName = "helpers.BasePlane"
7247: plane1 = BasePlane(doc, "XY")
7248: stepName = "doc.ProfileSets.Add"
7249: ps2 = doc.ProfileSets.Add()
7250: stepName = "ps2.Profiles.Add"
7251: profile3 = ps2.Profiles.Add(plane1)
7252: stepName = "profile3.Lines2d.AddBy2Points"
7253: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1))
7254: stepName = "profile3.Lines2d.AddBy2Points"
7255: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, -0.02, 0.0, 0), Coordinate(profile3, 0.03, -0.02, 0.0, 1), Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1))
7256: stepName = "profile3.Lines2d.AddBy2Points"
7257: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.02, 0.0, 0), Coordinate(profile3, 0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1))
7258: stepName = "profile3.Lines2d.AddBy2Points"
7259: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.03, 0.02, 0.0, 0), Coordinate(profile3, -0.03, 0.02, 0.0, 1), Coordinate(profile3, -0.03, -0.02, 0.0, 0), Coordinate(profile3, -0.03, -0.02, 0.0, 1))
7260: stepName = "profile3.Relations2d.AddKeypoint"
7261: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7262: stepName = "profile3.Relations2d.AddKeypoint"
7263: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7264: stepName = "profile3.Relations2d.AddKeypoint"
7265: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7266: stepName = "profile3.Relations2d.AddKeypoint"
7267: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7268: stepName = "profile3.Relations2d.AddFix"
7269: profile3.Relations2d.AddFix(line4)
7270: stepName = "profile3.Relations2d.AddFix"
7271: profile3.Relations2d.AddFix(line6)
7272: stepName = "profile3.Dimensions.Constraint"
7273: profile3.Dimensions.Constraint = False
7274: stepName = "profile3.Dimensions.AddLength"
7275: dimension8 = profile3.Dimensions.AddLength(line4)
7276: stepName = "profile3.Dimensions.AddLength"
7277: dimension9 = profile3.Dimensions.AddLength(line5)
7278: stepName = "profile3.End"
7279: validation10 = profile3.[End](12)
7280: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7281: stepName = "profile3.Visible"
7282: profile3.Visible = False
7283: stepName = "helpers.BodyVolume"
7284: volume11 = BodyVolume(doc)
7285: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7286: array142 = TypedArray("Profile", New Object() {profile3})
7287: model = doc.Models.AddFiniteExtrudedProtrusion(1, array142, PlaneSide(plane1, 2, 2), 0.005)
7288: stepName = "helpers.CheckFeature"
7289: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7290: stepName = "model.ExtrudedProtrusions.Item"
7291: feature12 = model.ExtrudedProtrusions.Item(1)
7292: stepName = "helpers.FaceAt"
7293: face13 = FaceAt(model, 0.0, 0.0, 0.005, 0, 0, 1)
7294: stepName = "doc.RefPlanes.AddParallelByDistance"
7295: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7296: stepName = "doc.ProfileSets.Add"
7297: ps15 = doc.ProfileSets.Add()
7298: stepName = "ps15.Profiles.Add"
7299: profile16 = ps15.Profiles.Add(plane14)
7300: stepName = "profile16.Holes2d.Add"
7301: point17 = profile16.Holes2d.Add(Coordinate(profile16, 0.0, 0.0, 0.005, 0), Coordinate(profile16, 0.0, 0.0, 0.005, 1))
7302: stepName = "profile16.End"
7303: validation18 = profile16.[End](1)
7304: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
7305: stepName = "profile16.Visible"
7306: profile16.Visible = False
7307: stepName = "doc.HoleDataCollection.Add"
7308: holedata19 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.004, 0.0, 0.0, 0.0, 0.0, 0)
7309: stepName = "helpers.BodyVolume"
7310: volume21 = BodyVolume(doc)
7311: stepName = "model.Holes.AddThroughAll"
7312: hole20 = model.Holes.AddThroughAll(profile16, 1, holedata19)
7313: stepName = "helpers.CheckFeature"
7314: CheckFeature(doc, hole20, volume21, "change", "model.Holes.AddThroughAll", False)
7315: stepName = "helpers.BasePlane"
7316: plane22 = BasePlane(doc, "XY")
7317: stepName = "helpers.BodyVolume"
7318: volume24 = BodyVolume(doc)
7319: stepName = "model.Patterns.AddByRectangular"
7320: array143 = TypedArray("Hole", New Object() {hole20})
7321: pattern23 = model.Patterns.AddByRectangular(1, array143, plane22, 3, 2, 0.01, 0.01, 0, ApiConstant("PatternOffsetTypeConstants", "sePatternFixedOffset"), 0)
7322: stepName = "helpers.CheckFeature"
7323: CheckFeature(doc, pattern23, volume24, "change", "model.Patterns.AddByRectangular", False)
            Case "X13a"
7325: stepName = "helpers.BasePlane"
7326: plane1 = BasePlane(doc, "XZ")
7327: stepName = "doc.ProfileSets.Add"
7328: ps2 = doc.ProfileSets.Add()
7329: stepName = "ps2.Profiles.Add"
7330: profile3 = ps2.Profiles.Add(plane1)
7331: stepName = "profile3.Lines2d.AddBy2Points"
7332: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7333: stepName = "profile3.Lines2d.AddBy2Points"
7334: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
7335: stepName = "profile3.Lines2d.AddBy2Points"
7336: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
7337: stepName = "profile3.Lines2d.AddBy2Points"
7338: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7339: stepName = "profile3.Relations2d.AddKeypoint"
7340: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7341: stepName = "profile3.Relations2d.AddKeypoint"
7342: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7343: stepName = "profile3.Relations2d.AddKeypoint"
7344: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7345: stepName = "profile3.Relations2d.AddKeypoint"
7346: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7347: stepName = "profile3.Relations2d.AddFix"
7348: profile3.Relations2d.AddFix(line4)
7349: stepName = "profile3.Relations2d.AddFix"
7350: profile3.Relations2d.AddFix(line6)
7351: stepName = "profile3.Dimensions.Constraint"
7352: profile3.Dimensions.Constraint = False
7353: stepName = "profile3.Dimensions.AddLength"
7354: dimension8 = profile3.Dimensions.AddLength(line4)
7355: stepName = "profile3.Dimensions.AddLength"
7356: dimension9 = profile3.Dimensions.AddLength(line5)
7357: stepName = "profile3.End"
7358: validation10 = profile3.[End](12)
7359: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7360: stepName = "profile3.Visible"
7361: profile3.Visible = False
7362: stepName = "profile3.Lines2d.AddBy2Points"
7363: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
7364: stepName = "profile3.SetAxisOfRevolution"
7365: axis12 = profile3.SetAxisOfRevolution(axisline11)
7366: stepName = "helpers.BodyVolume"
7367: volume13 = BodyVolume(doc)
7368: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
7369: array144 = TypedArray("Profile", New Object() {profile3})
7370: model = doc.Models.AddFiniteRevolvedProtrusion(1, array144, axis12, 2, 4.71238898038469)
7371: stepName = "helpers.CheckFeature"
7372: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
7373: stepName = "model.RevolvedProtrusions.Item"
7374: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X13b"
7376: stepName = "helpers.BasePlane"
7377: plane1 = BasePlane(doc, "XZ")
7378: stepName = "doc.ProfileSets.Add"
7379: ps2 = doc.ProfileSets.Add()
7380: stepName = "ps2.Profiles.Add"
7381: profile3 = ps2.Profiles.Add(plane1)
7382: stepName = "profile3.Lines2d.AddBy2Points"
7383: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1))
7384: stepName = "profile3.Lines2d.AddBy2Points"
7385: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.0, 0), Coordinate(profile3, 0.03, 0.0, 0.0, 1), Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1))
7386: stepName = "profile3.Lines2d.AddBy2Points"
7387: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.03, 0.0, 0.04, 0), Coordinate(profile3, 0.03, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1))
7388: stepName = "profile3.Lines2d.AddBy2Points"
7389: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.02, 0.0, 0.04, 0), Coordinate(profile3, 0.02, 0.0, 0.04, 1), Coordinate(profile3, 0.02, 0.0, 0.0, 0), Coordinate(profile3, 0.02, 0.0, 0.0, 1))
7390: stepName = "profile3.Relations2d.AddKeypoint"
7391: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7392: stepName = "profile3.Relations2d.AddKeypoint"
7393: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7394: stepName = "profile3.Relations2d.AddKeypoint"
7395: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7396: stepName = "profile3.Relations2d.AddKeypoint"
7397: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7398: stepName = "profile3.Relations2d.AddFix"
7399: profile3.Relations2d.AddFix(line4)
7400: stepName = "profile3.Relations2d.AddFix"
7401: profile3.Relations2d.AddFix(line6)
7402: stepName = "profile3.Dimensions.Constraint"
7403: profile3.Dimensions.Constraint = False
7404: stepName = "profile3.Dimensions.AddLength"
7405: dimension8 = profile3.Dimensions.AddLength(line4)
7406: stepName = "profile3.Dimensions.AddLength"
7407: dimension9 = profile3.Dimensions.AddLength(line5)
7408: stepName = "profile3.End"
7409: validation10 = profile3.[End](12)
7410: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7411: stepName = "profile3.Visible"
7412: profile3.Visible = False
7413: stepName = "profile3.Lines2d.AddBy2Points"
7414: axisline11 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.1, 0), Coordinate(profile3, 0.0, 0.0, 0.1, 1))
7415: stepName = "profile3.SetAxisOfRevolution"
7416: axis12 = profile3.SetAxisOfRevolution(axisline11)
7417: stepName = "helpers.BodyVolume"
7418: volume13 = BodyVolume(doc)
7419: stepName = "doc.Models.AddFiniteRevolvedProtrusion"
7420: array145 = TypedArray("Profile", New Object() {profile3})
7421: model = doc.Models.AddFiniteRevolvedProtrusion(1, array145, axis12, 1, 4.71238898038469)
7422: stepName = "helpers.CheckFeature"
7423: CheckFeature(doc, model, volume13, "add", "doc.Models.AddFiniteRevolvedProtrusion", True)
7424: stepName = "model.RevolvedProtrusions.Item"
7425: feature14 = model.RevolvedProtrusions.Item(1)
            Case "X14a"
7427: stepName = "helpers.BasePlane"
7428: plane1 = BasePlane(doc, "XY")
7429: stepName = "doc.ProfileSets.Add"
7430: ps2 = doc.ProfileSets.Add()
7431: stepName = "ps2.Profiles.Add"
7432: profile3 = ps2.Profiles.Add(plane1)
7433: stepName = "profile3.Lines2d.AddBy2Points"
7434: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7435: stepName = "profile3.Lines2d.AddBy2Points"
7436: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7437: stepName = "profile3.Lines2d.AddBy2Points"
7438: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7439: stepName = "profile3.Lines2d.AddBy2Points"
7440: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7441: stepName = "profile3.Relations2d.AddKeypoint"
7442: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7443: stepName = "profile3.Relations2d.AddKeypoint"
7444: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7445: stepName = "profile3.Relations2d.AddKeypoint"
7446: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7447: stepName = "profile3.Relations2d.AddKeypoint"
7448: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7449: stepName = "profile3.Relations2d.AddFix"
7450: profile3.Relations2d.AddFix(line4)
7451: stepName = "profile3.Relations2d.AddFix"
7452: profile3.Relations2d.AddFix(line6)
7453: stepName = "profile3.Dimensions.Constraint"
7454: profile3.Dimensions.Constraint = False
7455: stepName = "profile3.Dimensions.AddLength"
7456: dimension8 = profile3.Dimensions.AddLength(line4)
7457: stepName = "profile3.Dimensions.AddLength"
7458: dimension9 = profile3.Dimensions.AddLength(line5)
7459: stepName = "profile3.End"
7460: validation10 = profile3.[End](12)
7461: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7462: stepName = "profile3.Visible"
7463: profile3.Visible = False
7464: stepName = "helpers.BodyVolume"
7465: volume11 = BodyVolume(doc)
7466: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7467: array146 = TypedArray("Profile", New Object() {profile3})
7468: model = doc.Models.AddFiniteExtrudedProtrusion(1, array146, PlaneSide(plane1, 2, 2), 0.01)
7469: stepName = "helpers.CheckFeature"
7470: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7471: stepName = "model.ExtrudedProtrusions.Item"
7472: feature12 = model.ExtrudedProtrusions.Item(1)
7473: stepName = "helpers.FaceAt"
7474: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
7475: stepName = "doc.RefPlanes.AddParallelByDistance"
7476: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7477: stepName = "doc.ProfileSets.Add"
7478: ps15 = doc.ProfileSets.Add()
7479: stepName = "ps15.Profiles.Add"
7480: profile16 = ps15.Profiles.Add(plane14)
7481: stepName = "profile16.Lines2d.AddBy2Points"
7482: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
7483: stepName = "profile16.Lines2d.AddBy2Points"
7484: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
7485: stepName = "profile16.Lines2d.AddBy2Points"
7486: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
7487: stepName = "profile16.Lines2d.AddBy2Points"
7488: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
7489: stepName = "profile16.Relations2d.AddKeypoint"
7490: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
7491: stepName = "profile16.Relations2d.AddKeypoint"
7492: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
7493: stepName = "profile16.Relations2d.AddKeypoint"
7494: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
7495: stepName = "profile16.Relations2d.AddKeypoint"
7496: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
7497: stepName = "profile16.Relations2d.AddFix"
7498: profile16.Relations2d.AddFix(line17)
7499: stepName = "profile16.Relations2d.AddFix"
7500: profile16.Relations2d.AddFix(line19)
7501: stepName = "profile16.Dimensions.Constraint"
7502: profile16.Dimensions.Constraint = False
7503: stepName = "profile16.Dimensions.AddLength"
7504: dimension21 = profile16.Dimensions.AddLength(line17)
7505: stepName = "profile16.Dimensions.AddLength"
7506: dimension22 = profile16.Dimensions.AddLength(line18)
7507: stepName = "profile16.End"
7508: validation23 = profile16.[End](1)
7509: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
7510: stepName = "profile16.Visible"
7511: profile16.Visible = False
7512: stepName = "helpers.BodyVolume"
7513: volume25 = BodyVolume(doc)
7514: stepName = "model.ExtrudedProtrusions.AddFinite"
7515: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
7516: stepName = "helpers.CheckFeature"
7517: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
7518: stepName = "helpers.EdgeAt"
7519: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
7520: stepName = "helpers.EdgeAt"
7521: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
7522: stepName = "helpers.EdgeAt"
7523: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
7524: stepName = "helpers.EdgeAt"
7525: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
7526: stepName = "helpers.BodyVolume"
7527: volume31 = BodyVolume(doc)
7528: stepName = "model.Rounds.Add"
7529: array147 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
7530: array148 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
7531: round30 = model.Rounds.Add(4, array147, array148)
7532: stepName = "helpers.CheckFeature"
7533: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
7534: stepName = "helpers.BasePlane"
7535: plane32 = BasePlane(doc, "XZ")
7536: stepName = "helpers.BodyVolume"
7537: volume34 = BodyVolume(doc)
7538: stepName = "model.MirrorCopies.Add"
7539: array149 = TypedArray("Object", New Object() {feature24, round30})
7540: mirror33 = model.MirrorCopies.Add(plane32, 2, array149)
7541: stepName = "helpers.CheckFeature"
7542: CheckFeature(doc, mirror33, volume34, "change", "model.MirrorCopies.Add", False)
            Case "X14b"
7544: stepName = "helpers.BasePlane"
7545: plane1 = BasePlane(doc, "XY")
7546: stepName = "doc.ProfileSets.Add"
7547: ps2 = doc.ProfileSets.Add()
7548: stepName = "ps2.Profiles.Add"
7549: profile3 = ps2.Profiles.Add(plane1)
7550: stepName = "profile3.Lines2d.AddBy2Points"
7551: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7552: stepName = "profile3.Lines2d.AddBy2Points"
7553: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7554: stepName = "profile3.Lines2d.AddBy2Points"
7555: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7556: stepName = "profile3.Lines2d.AddBy2Points"
7557: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7558: stepName = "profile3.Relations2d.AddKeypoint"
7559: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7560: stepName = "profile3.Relations2d.AddKeypoint"
7561: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7562: stepName = "profile3.Relations2d.AddKeypoint"
7563: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7564: stepName = "profile3.Relations2d.AddKeypoint"
7565: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7566: stepName = "profile3.Relations2d.AddFix"
7567: profile3.Relations2d.AddFix(line4)
7568: stepName = "profile3.Relations2d.AddFix"
7569: profile3.Relations2d.AddFix(line6)
7570: stepName = "profile3.Dimensions.Constraint"
7571: profile3.Dimensions.Constraint = False
7572: stepName = "profile3.Dimensions.AddLength"
7573: dimension8 = profile3.Dimensions.AddLength(line4)
7574: stepName = "profile3.Dimensions.AddLength"
7575: dimension9 = profile3.Dimensions.AddLength(line5)
7576: stepName = "profile3.End"
7577: validation10 = profile3.[End](12)
7578: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7579: stepName = "profile3.Visible"
7580: profile3.Visible = False
7581: stepName = "helpers.BodyVolume"
7582: volume11 = BodyVolume(doc)
7583: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7584: array150 = TypedArray("Profile", New Object() {profile3})
7585: model = doc.Models.AddFiniteExtrudedProtrusion(1, array150, PlaneSide(plane1, 2, 2), 0.01)
7586: stepName = "helpers.CheckFeature"
7587: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7588: stepName = "model.ExtrudedProtrusions.Item"
7589: feature12 = model.ExtrudedProtrusions.Item(1)
7590: stepName = "helpers.FaceAt"
7591: face13 = FaceAt(model, 0.0, 0.015, 0.005, 0, 1, 0)
7592: stepName = "doc.RefPlanes.AddParallelByDistance"
7593: plane14 = doc.RefPlanes.AddParallelByDistance(face13, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
7594: stepName = "doc.ProfileSets.Add"
7595: ps15 = doc.ProfileSets.Add()
7596: stepName = "ps15.Profiles.Add"
7597: profile16 = ps15.Profiles.Add(plane14)
7598: stepName = "profile16.Lines2d.AddBy2Points"
7599: line17 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1))
7600: stepName = "profile16.Lines2d.AddBy2Points"
7601: line18 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0025, 0), Coordinate(profile16, 0.0025, 0.015, 0.0025, 1), Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1))
7602: stepName = "profile16.Lines2d.AddBy2Points"
7603: line19 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, 0.0025, 0.015, 0.0075, 0), Coordinate(profile16, 0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1))
7604: stepName = "profile16.Lines2d.AddBy2Points"
7605: line20 = profile16.Lines2d.AddBy2Points(Coordinate(profile16, -0.0025, 0.015, 0.0075, 0), Coordinate(profile16, -0.0025, 0.015, 0.0075, 1), Coordinate(profile16, -0.0025, 0.015, 0.0025, 0), Coordinate(profile16, -0.0025, 0.015, 0.0025, 1))
7606: stepName = "profile16.Relations2d.AddKeypoint"
7607: profile16.Relations2d.AddKeypoint(line17, 1, line18, 0)
7608: stepName = "profile16.Relations2d.AddKeypoint"
7609: profile16.Relations2d.AddKeypoint(line18, 1, line19, 0)
7610: stepName = "profile16.Relations2d.AddKeypoint"
7611: profile16.Relations2d.AddKeypoint(line19, 1, line20, 0)
7612: stepName = "profile16.Relations2d.AddKeypoint"
7613: profile16.Relations2d.AddKeypoint(line20, 1, line17, 0)
7614: stepName = "profile16.Relations2d.AddFix"
7615: profile16.Relations2d.AddFix(line17)
7616: stepName = "profile16.Relations2d.AddFix"
7617: profile16.Relations2d.AddFix(line19)
7618: stepName = "profile16.Dimensions.Constraint"
7619: profile16.Dimensions.Constraint = False
7620: stepName = "profile16.Dimensions.AddLength"
7621: dimension21 = profile16.Dimensions.AddLength(line17)
7622: stepName = "profile16.Dimensions.AddLength"
7623: dimension22 = profile16.Dimensions.AddLength(line18)
7624: stepName = "profile16.End"
7625: validation23 = profile16.[End](1)
7626: If CInt(validation23) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation23))
7627: stepName = "profile16.Visible"
7628: profile16.Visible = False
7629: stepName = "helpers.BodyVolume"
7630: volume25 = BodyVolume(doc)
7631: stepName = "model.ExtrudedProtrusions.AddFinite"
7632: feature24 = model.ExtrudedProtrusions.AddFinite(profile16, 1, PlaneSide(plane14, 1, 2), 0.005)
7633: stepName = "helpers.CheckFeature"
7634: CheckFeature(doc, feature24, volume25, "add", "model.ExtrudedProtrusions.AddFinite", False)
7635: stepName = "helpers.EdgeAt"
7636: edge26 = EdgeAt(model, -0.0025, 0.0175, 0.0025, 1)
7637: stepName = "helpers.EdgeAt"
7638: edge27 = EdgeAt(model, -0.0025, 0.0175, 0.0075, 1)
7639: stepName = "helpers.EdgeAt"
7640: edge28 = EdgeAt(model, 0.0025, 0.0175, 0.0025, 1)
7641: stepName = "helpers.EdgeAt"
7642: edge29 = EdgeAt(model, 0.0025, 0.0175, 0.0075, 1)
7643: stepName = "helpers.BodyVolume"
7644: volume31 = BodyVolume(doc)
7645: stepName = "model.Rounds.Add"
7646: array151 = TypedArray("Edge", New Object() {edge26, edge27, edge28, edge29})
7647: array152 = TypedArray("Double", New Object() {0.001, 0.001, 0.001, 0.001})
7648: round30 = model.Rounds.Add(4, array151, array152)
7649: stepName = "helpers.CheckFeature"
7650: CheckFeature(doc, round30, volume31, "change", "model.Rounds.Add", False)
7651: stepName = "helpers.BasePlane"
7652: plane32 = BasePlane(doc, "XZ")
7653: stepName = "helpers.BodyVolume"
7654: volume34 = BodyVolume(doc)
7655: stepName = "model.MirrorCopies.Add"
7656: array153 = TypedArray("ExtrudedProtrusion", New Object() {feature24})
7657: mirror33 = model.MirrorCopies.Add(plane32, 1, array153)
7658: stepName = "helpers.CheckFeature"
7659: CheckFeature(doc, mirror33, volume34, "add", "model.MirrorCopies.Add", False)
            Case "X15a"
7661: stepName = "helpers.BasePlane"
7662: plane1 = BasePlane(doc, "XY")
7663: stepName = "doc.ProfileSets.Add"
7664: ps2 = doc.ProfileSets.Add()
7665: stepName = "ps2.Profiles.Add"
7666: profile3 = ps2.Profiles.Add(plane1)
7667: stepName = "profile3.Lines2d.AddBy2Points"
7668: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7669: stepName = "profile3.Lines2d.AddBy2Points"
7670: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7671: stepName = "profile3.Lines2d.AddBy2Points"
7672: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7673: stepName = "profile3.Lines2d.AddBy2Points"
7674: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7675: stepName = "profile3.Relations2d.AddKeypoint"
7676: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7677: stepName = "profile3.Relations2d.AddKeypoint"
7678: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7679: stepName = "profile3.Relations2d.AddKeypoint"
7680: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7681: stepName = "profile3.Relations2d.AddKeypoint"
7682: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7683: stepName = "profile3.Relations2d.AddFix"
7684: profile3.Relations2d.AddFix(line4)
7685: stepName = "profile3.Relations2d.AddFix"
7686: profile3.Relations2d.AddFix(line6)
7687: stepName = "profile3.Dimensions.Constraint"
7688: profile3.Dimensions.Constraint = False
7689: stepName = "profile3.Dimensions.AddLength"
7690: dimension8 = profile3.Dimensions.AddLength(line4)
7691: stepName = "profile3.Dimensions.AddLength"
7692: dimension9 = profile3.Dimensions.AddLength(line5)
7693: stepName = "profile3.End"
7694: validation10 = profile3.[End](12)
7695: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7696: stepName = "profile3.Visible"
7697: profile3.Visible = False
7698: stepName = "helpers.BodyVolume"
7699: volume11 = BodyVolume(doc)
7700: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7701: array154 = TypedArray("Profile", New Object() {profile3})
7702: model = doc.Models.AddFiniteExtrudedProtrusion(1, array154, PlaneSide(plane1, 2, 2), 0.01)
7703: stepName = "helpers.CheckFeature"
7704: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7705: stepName = "model.ExtrudedProtrusions.Item"
7706: feature12 = model.ExtrudedProtrusions.Item(1)
7707: stepName = "helpers.EdgeAt"
7708: edge13 = EdgeAt(model, 0.01, 0.0, 0.01, 1)
7709: stepName = "helpers.BodyVolume"
7710: volume15 = BodyVolume(doc)
7711: stepName = "model.Chamfers.AddEqualSetback"
7712: array155 = TypedArray("Edge", New Object() {edge13})
7713: chamfer14 = model.Chamfers.AddEqualSetback(1, array155, 0.001)
7714: stepName = "helpers.CheckFeature"
7715: CheckFeature(doc, chamfer14, volume15, "change", "model.Chamfers.AddEqualSetback", False)
7716: stepName = "helpers.EdgeAt"
7717: edge16 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
7718: stepName = "helpers.BodyVolume"
7719: volume18 = BodyVolume(doc)
7720: stepName = "model.Rounds.Add"
7721: array156 = TypedArray("Edge", New Object() {edge16})
7722: array157 = TypedArray("Double", New Object() {0.002})
7723: round17 = model.Rounds.Add(1, array156, array157)
7724: stepName = "helpers.CheckFeature"
7725: CheckFeature(doc, round17, volume18, "change", "model.Rounds.Add", False)
            Case "X15b"
7727: stepName = "helpers.BasePlane"
7728: plane1 = BasePlane(doc, "XY")
7729: stepName = "doc.ProfileSets.Add"
7730: ps2 = doc.ProfileSets.Add()
7731: stepName = "ps2.Profiles.Add"
7732: profile3 = ps2.Profiles.Add(plane1)
7733: stepName = "profile3.Lines2d.AddBy2Points"
7734: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7735: stepName = "profile3.Lines2d.AddBy2Points"
7736: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7737: stepName = "profile3.Lines2d.AddBy2Points"
7738: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7739: stepName = "profile3.Lines2d.AddBy2Points"
7740: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7741: stepName = "profile3.Relations2d.AddKeypoint"
7742: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7743: stepName = "profile3.Relations2d.AddKeypoint"
7744: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7745: stepName = "profile3.Relations2d.AddKeypoint"
7746: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7747: stepName = "profile3.Relations2d.AddKeypoint"
7748: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7749: stepName = "profile3.Relations2d.AddFix"
7750: profile3.Relations2d.AddFix(line4)
7751: stepName = "profile3.Relations2d.AddFix"
7752: profile3.Relations2d.AddFix(line6)
7753: stepName = "profile3.Dimensions.Constraint"
7754: profile3.Dimensions.Constraint = False
7755: stepName = "profile3.Dimensions.AddLength"
7756: dimension8 = profile3.Dimensions.AddLength(line4)
7757: stepName = "profile3.Dimensions.AddLength"
7758: dimension9 = profile3.Dimensions.AddLength(line5)
7759: stepName = "profile3.End"
7760: validation10 = profile3.[End](12)
7761: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7762: stepName = "profile3.Visible"
7763: profile3.Visible = False
7764: stepName = "helpers.BodyVolume"
7765: volume11 = BodyVolume(doc)
7766: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7767: array158 = TypedArray("Profile", New Object() {profile3})
7768: model = doc.Models.AddFiniteExtrudedProtrusion(1, array158, PlaneSide(plane1, 2, 2), 0.01)
7769: stepName = "helpers.CheckFeature"
7770: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7771: stepName = "model.ExtrudedProtrusions.Item"
7772: feature12 = model.ExtrudedProtrusions.Item(1)
7773: stepName = "helpers.EdgeAt"
7774: edge13 = EdgeAt(model, 0.01, 0.015, 0.005, 2)
7775: stepName = "helpers.BodyVolume"
7776: volume15 = BodyVolume(doc)
7777: stepName = "model.Rounds.Add"
7778: array159 = TypedArray("Edge", New Object() {edge13})
7779: array160 = TypedArray("Double", New Object() {0.002})
7780: round14 = model.Rounds.Add(1, array159, array160)
7781: stepName = "helpers.CheckFeature"
7782: CheckFeature(doc, round14, volume15, "change", "model.Rounds.Add", False)
            Case "E01a"
7784: stepName = "helpers.BasePlane"
7785: plane1 = BasePlane(doc, "XY")
7786: stepName = "doc.RefPlanes.AddParallelByDistance"
7787: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
7788: stepName = "helpers.BasePlane"
7789: plane3 = BasePlane(doc, "XY")
7790: stepName = "doc.RefPlanes.AddParallelByDistance"
7791: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
7792: stepName = "helpers.BasePlane"
7793: plane5 = BasePlane(doc, "XY")
7794: stepName = "doc.ProfileSets.Add"
7795: ps6 = doc.ProfileSets.Add()
7796: stepName = "ps6.Profiles.Add"
7797: profile7 = ps6.Profiles.Add(plane5)
7798: stepName = "profile7.Lines2d.AddBy2Points"
7799: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
7800: stepName = "profile7.Lines2d.AddBy2Points"
7801: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
7802: stepName = "profile7.Lines2d.AddBy2Points"
7803: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
7804: stepName = "profile7.Lines2d.AddBy2Points"
7805: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
7806: stepName = "profile7.Relations2d.AddKeypoint"
7807: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
7808: stepName = "profile7.Relations2d.AddKeypoint"
7809: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
7810: stepName = "profile7.Relations2d.AddKeypoint"
7811: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
7812: stepName = "profile7.Relations2d.AddKeypoint"
7813: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
7814: stepName = "profile7.Relations2d.AddFix"
7815: profile7.Relations2d.AddFix(line8)
7816: stepName = "profile7.Relations2d.AddFix"
7817: profile7.Relations2d.AddFix(line10)
7818: stepName = "profile7.Dimensions.Constraint"
7819: profile7.Dimensions.Constraint = False
7820: stepName = "profile7.Dimensions.AddLength"
7821: dimension12 = profile7.Dimensions.AddLength(line8)
7822: stepName = "profile7.Dimensions.AddLength"
7823: dimension13 = profile7.Dimensions.AddLength(line9)
7824: stepName = "profile7.End"
7825: validation14 = profile7.[End](12)
7826: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
7827: stepName = "profile7.Visible"
7828: profile7.Visible = False
7829: stepName = "helpers.BodyVolume"
7830: volume15 = BodyVolume(doc)
7831: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7832: array161 = TypedArray("Profile", New Object() {profile7})
7833: model = doc.Models.AddFiniteExtrudedProtrusion(1, array161, PlaneSide(plane5, 2, 2), 0.01)
7834: stepName = "helpers.CheckFeature"
7835: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7836: stepName = "model.ExtrudedProtrusions.Item"
7837: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E01b"
7839: stepName = "helpers.BasePlane"
7840: plane1 = BasePlane(doc, "XY")
7841: stepName = "doc.RefPlanes.AddParallelByDistance"
7842: plane2 = doc.RefPlanes.AddParallelByDistance(plane1, 0.012, PlaneSide(plane1, 2, 2))
7843: stepName = "helpers.BasePlane"
7844: plane3 = BasePlane(doc, "XY")
7845: stepName = "doc.RefPlanes.AddParallelByDistance"
7846: plane4 = doc.RefPlanes.AddParallelByDistance(plane3, 0.003, PlaneSide(plane3, 2, 1))
7847: stepName = "helpers.BasePlane"
7848: plane5 = BasePlane(doc, "XY")
7849: stepName = "doc.ProfileSets.Add"
7850: ps6 = doc.ProfileSets.Add()
7851: stepName = "ps6.Profiles.Add"
7852: profile7 = ps6.Profiles.Add(plane5)
7853: stepName = "profile7.Lines2d.AddBy2Points"
7854: line8 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1))
7855: stepName = "profile7.Lines2d.AddBy2Points"
7856: line9 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, -0.015, 0.0, 0), Coordinate(profile7, 0.01, -0.015, 0.0, 1), Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1))
7857: stepName = "profile7.Lines2d.AddBy2Points"
7858: line10 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, 0.01, 0.015, 0.0, 0), Coordinate(profile7, 0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1))
7859: stepName = "profile7.Lines2d.AddBy2Points"
7860: line11 = profile7.Lines2d.AddBy2Points(Coordinate(profile7, -0.01, 0.015, 0.0, 0), Coordinate(profile7, -0.01, 0.015, 0.0, 1), Coordinate(profile7, -0.01, -0.015, 0.0, 0), Coordinate(profile7, -0.01, -0.015, 0.0, 1))
7861: stepName = "profile7.Relations2d.AddKeypoint"
7862: profile7.Relations2d.AddKeypoint(line8, 1, line9, 0)
7863: stepName = "profile7.Relations2d.AddKeypoint"
7864: profile7.Relations2d.AddKeypoint(line9, 1, line10, 0)
7865: stepName = "profile7.Relations2d.AddKeypoint"
7866: profile7.Relations2d.AddKeypoint(line10, 1, line11, 0)
7867: stepName = "profile7.Relations2d.AddKeypoint"
7868: profile7.Relations2d.AddKeypoint(line11, 1, line8, 0)
7869: stepName = "profile7.Relations2d.AddFix"
7870: profile7.Relations2d.AddFix(line8)
7871: stepName = "profile7.Relations2d.AddFix"
7872: profile7.Relations2d.AddFix(line10)
7873: stepName = "profile7.Dimensions.Constraint"
7874: profile7.Dimensions.Constraint = False
7875: stepName = "profile7.Dimensions.AddLength"
7876: dimension12 = profile7.Dimensions.AddLength(line8)
7877: stepName = "profile7.Dimensions.AddLength"
7878: dimension13 = profile7.Dimensions.AddLength(line9)
7879: stepName = "profile7.End"
7880: validation14 = profile7.[End](12)
7881: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
7882: stepName = "profile7.Visible"
7883: profile7.Visible = False
7884: stepName = "helpers.BodyVolume"
7885: volume15 = BodyVolume(doc)
7886: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7887: array162 = TypedArray("Profile", New Object() {profile7})
7888: model = doc.Models.AddFiniteExtrudedProtrusion(1, array162, PlaneSide(plane5, 2, 3), 0.01)
7889: stepName = "helpers.CheckFeature"
7890: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7891: stepName = "model.ExtrudedProtrusions.Item"
7892: feature16 = model.ExtrudedProtrusions.Item(1)
            Case "E02b"
7894: stepName = "helpers.BasePlane"
7895: plane1 = BasePlane(doc, "XY")
7896: stepName = "doc.ProfileSets.Add"
7897: ps2 = doc.ProfileSets.Add()
7898: stepName = "ps2.Profiles.Add"
7899: profile3 = ps2.Profiles.Add(plane1)
7900: stepName = "profile3.Lines2d.AddBy2Points"
7901: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7902: stepName = "profile3.Lines2d.AddBy2Points"
7903: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7904: stepName = "profile3.Lines2d.AddBy2Points"
7905: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7906: stepName = "profile3.Lines2d.AddBy2Points"
7907: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7908: stepName = "profile3.Relations2d.AddKeypoint"
7909: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7910: stepName = "profile3.Relations2d.AddKeypoint"
7911: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7912: stepName = "profile3.Relations2d.AddKeypoint"
7913: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7914: stepName = "profile3.Relations2d.AddKeypoint"
7915: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7916: stepName = "profile3.Relations2d.AddFix"
7917: profile3.Relations2d.AddFix(line4)
7918: stepName = "profile3.Relations2d.AddFix"
7919: profile3.Relations2d.AddFix(line6)
7920: stepName = "profile3.Dimensions.Constraint"
7921: profile3.Dimensions.Constraint = False
7922: stepName = "profile3.Dimensions.AddLength"
7923: dimension8 = profile3.Dimensions.AddLength(line4)
7924: stepName = "profile3.Dimensions.AddLength"
7925: dimension9 = profile3.Dimensions.AddLength(line5)
7926: stepName = "profile3.End"
7927: validation10 = profile3.[End](12)
7928: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
7929: stepName = "profile3.Visible"
7930: profile3.Visible = False
7931: stepName = "helpers.BodyVolume"
7932: volume11 = BodyVolume(doc)
7933: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
7934: array163 = TypedArray("Profile", New Object() {profile3})
7935: model = doc.Models.AddFiniteExtrudedProtrusion(1, array163, PlaneSide(plane1, 2, 2), 0.01)
7936: stepName = "helpers.CheckFeature"
7937: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
7938: stepName = "model.ExtrudedProtrusions.Item"
7939: feature12 = model.ExtrudedProtrusions.Item(1)
7940: stepName = "helpers.BasePlane"
7941: plane13 = BasePlane(doc, "XY")
7942: stepName = "doc.ProfileSets.Add"
7943: ps14 = doc.ProfileSets.Add()
7944: stepName = "ps14.Profiles.Add"
7945: profile15 = ps14.Profiles.Add(plane13)
7946: stepName = "profile15.Circles2d.AddByCenterRadius"
7947: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
7948: stepName = "profile15.Relations2d.AddFix"
7949: profile15.Relations2d.AddFix(circle16)
7950: stepName = "profile15.Dimensions.Constraint"
7951: profile15.Dimensions.Constraint = False
7952: stepName = "profile15.Dimensions.AddCircularDiameter"
7953: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
7954: stepName = "profile15.End"
7955: validation18 = profile15.[End](12)
7956: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
7957: stepName = "profile15.Visible"
7958: profile15.Visible = False
7959: stepName = "helpers.BodyVolume"
7960: volume20 = BodyVolume(doc)
7961: stepName = "model.ExtrudedProtrusions.AddFinite"
7962: feature19 = model.ExtrudedProtrusions.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
7963: stepName = "helpers.CheckFeature"
7964: CheckFeature(doc, feature19, volume20, "add", "model.ExtrudedProtrusions.AddFinite", False)
            Case "E02c"
7966: stepName = "helpers.BasePlane"
7967: plane1 = BasePlane(doc, "XY")
7968: stepName = "doc.ProfileSets.Add"
7969: ps2 = doc.ProfileSets.Add()
7970: stepName = "ps2.Profiles.Add"
7971: profile3 = ps2.Profiles.Add(plane1)
7972: stepName = "profile3.Lines2d.AddBy2Points"
7973: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
7974: stepName = "profile3.Lines2d.AddBy2Points"
7975: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
7976: stepName = "profile3.Lines2d.AddBy2Points"
7977: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
7978: stepName = "profile3.Lines2d.AddBy2Points"
7979: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
7980: stepName = "profile3.Relations2d.AddKeypoint"
7981: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
7982: stepName = "profile3.Relations2d.AddKeypoint"
7983: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
7984: stepName = "profile3.Relations2d.AddKeypoint"
7985: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
7986: stepName = "profile3.Relations2d.AddKeypoint"
7987: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
7988: stepName = "profile3.Relations2d.AddFix"
7989: profile3.Relations2d.AddFix(line4)
7990: stepName = "profile3.Relations2d.AddFix"
7991: profile3.Relations2d.AddFix(line6)
7992: stepName = "profile3.Dimensions.Constraint"
7993: profile3.Dimensions.Constraint = False
7994: stepName = "profile3.Dimensions.AddLength"
7995: dimension8 = profile3.Dimensions.AddLength(line4)
7996: stepName = "profile3.Dimensions.AddLength"
7997: dimension9 = profile3.Dimensions.AddLength(line5)
7998: stepName = "profile3.End"
7999: validation10 = profile3.[End](12)
8000: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8001: stepName = "profile3.Visible"
8002: profile3.Visible = False
8003: stepName = "helpers.BodyVolume"
8004: volume11 = BodyVolume(doc)
8005: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8006: array164 = TypedArray("Profile", New Object() {profile3})
8007: model = doc.Models.AddFiniteExtrudedProtrusion(1, array164, PlaneSide(plane1, 2, 2), 0.01)
8008: stepName = "helpers.CheckFeature"
8009: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8010: stepName = "model.ExtrudedProtrusions.Item"
8011: feature12 = model.ExtrudedProtrusions.Item(1)
8012: stepName = "helpers.BasePlane"
8013: plane13 = BasePlane(doc, "XY")
8014: stepName = "doc.ProfileSets.Add"
8015: ps14 = doc.ProfileSets.Add()
8016: stepName = "ps14.Profiles.Add"
8017: profile15 = ps14.Profiles.Add(plane13)
8018: stepName = "profile15.Circles2d.AddByCenterRadius"
8019: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
8020: stepName = "profile15.Relations2d.AddFix"
8021: profile15.Relations2d.AddFix(circle16)
8022: stepName = "profile15.Dimensions.Constraint"
8023: profile15.Dimensions.Constraint = False
8024: stepName = "profile15.Dimensions.AddCircularDiameter"
8025: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
8026: stepName = "profile15.End"
8027: validation18 = profile15.[End](12)
8028: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8029: stepName = "profile15.Visible"
8030: profile15.Visible = False
8031: stepName = "helpers.BodyVolume"
8032: volume20 = BodyVolume(doc)
8033: stepName = "model.ExtrudedCutouts.AddFinite"
8034: feature19 = model.ExtrudedCutouts.AddFinite(profile15, 1, PlaneSide(plane13, 2, 2), 0.015)
8035: stepName = "helpers.CheckFeature"
8036: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddFinite", False)
            Case "E02e"
8038: stepName = "helpers.BasePlane"
8039: plane1 = BasePlane(doc, "XY")
8040: stepName = "doc.ProfileSets.Add"
8041: ps2 = doc.ProfileSets.Add()
8042: stepName = "ps2.Profiles.Add"
8043: profile3 = ps2.Profiles.Add(plane1)
8044: stepName = "profile3.Lines2d.AddBy2Points"
8045: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1))
8046: stepName = "profile3.Lines2d.AddBy2Points"
8047: line5 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, -0.015, 0.0, 0), Coordinate(profile3, 0.01, -0.015, 0.0, 1), Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1))
8048: stepName = "profile3.Lines2d.AddBy2Points"
8049: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.01, 0.015, 0.0, 0), Coordinate(profile3, 0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1))
8050: stepName = "profile3.Lines2d.AddBy2Points"
8051: line7 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, -0.01, 0.015, 0.0, 0), Coordinate(profile3, -0.01, 0.015, 0.0, 1), Coordinate(profile3, -0.01, -0.015, 0.0, 0), Coordinate(profile3, -0.01, -0.015, 0.0, 1))
8052: stepName = "profile3.Relations2d.AddKeypoint"
8053: profile3.Relations2d.AddKeypoint(line4, 1, line5, 0)
8054: stepName = "profile3.Relations2d.AddKeypoint"
8055: profile3.Relations2d.AddKeypoint(line5, 1, line6, 0)
8056: stepName = "profile3.Relations2d.AddKeypoint"
8057: profile3.Relations2d.AddKeypoint(line6, 1, line7, 0)
8058: stepName = "profile3.Relations2d.AddKeypoint"
8059: profile3.Relations2d.AddKeypoint(line7, 1, line4, 0)
8060: stepName = "profile3.Relations2d.AddFix"
8061: profile3.Relations2d.AddFix(line4)
8062: stepName = "profile3.Relations2d.AddFix"
8063: profile3.Relations2d.AddFix(line6)
8064: stepName = "profile3.Dimensions.Constraint"
8065: profile3.Dimensions.Constraint = False
8066: stepName = "profile3.Dimensions.AddLength"
8067: dimension8 = profile3.Dimensions.AddLength(line4)
8068: stepName = "profile3.Dimensions.AddLength"
8069: dimension9 = profile3.Dimensions.AddLength(line5)
8070: stepName = "profile3.End"
8071: validation10 = profile3.[End](12)
8072: If CInt(validation10) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation10))
8073: stepName = "profile3.Visible"
8074: profile3.Visible = False
8075: stepName = "helpers.BodyVolume"
8076: volume11 = BodyVolume(doc)
8077: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8078: array165 = TypedArray("Profile", New Object() {profile3})
8079: model = doc.Models.AddFiniteExtrudedProtrusion(1, array165, PlaneSide(plane1, 2, 2), 0.01)
8080: stepName = "helpers.CheckFeature"
8081: CheckFeature(doc, model, volume11, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8082: stepName = "model.ExtrudedProtrusions.Item"
8083: feature12 = model.ExtrudedProtrusions.Item(1)
8084: stepName = "helpers.BasePlane"
8085: plane13 = BasePlane(doc, "XY")
8086: stepName = "doc.ProfileSets.Add"
8087: ps14 = doc.ProfileSets.Add()
8088: stepName = "ps14.Profiles.Add"
8089: profile15 = ps14.Profiles.Add(plane13)
8090: stepName = "profile15.Circles2d.AddByCenterRadius"
8091: circle16 = profile15.Circles2d.AddByCenterRadius(Coordinate(profile15, 0.0, 0.0, 0.0, 0), Coordinate(profile15, 0.0, 0.0, 0.0, 1), 0.008)
8092: stepName = "profile15.Relations2d.AddFix"
8093: profile15.Relations2d.AddFix(circle16)
8094: stepName = "profile15.Dimensions.Constraint"
8095: profile15.Dimensions.Constraint = False
8096: stepName = "profile15.Dimensions.AddCircularDiameter"
8097: dimension17 = profile15.Dimensions.AddCircularDiameter(circle16)
8098: stepName = "profile15.End"
8099: validation18 = profile15.[End](12)
8100: If CInt(validation18) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation18))
8101: stepName = "profile15.Visible"
8102: profile15.Visible = False
8103: stepName = "helpers.BodyVolume"
8104: volume20 = BodyVolume(doc)
8105: stepName = "model.ExtrudedCutouts.AddThroughAll"
8106: feature19 = model.ExtrudedCutouts.AddThroughAll(profile15, 1, PlaneSide(plane13, 2, 2))
8107: stepName = "helpers.CheckFeature"
8108: CheckFeature(doc, feature19, volume20, "change", "model.ExtrudedCutouts.AddThroughAll", False)
            Case "D04a"
8110: stepName = "helpers.BasePlane"
8111: plane1 = BasePlane(doc, "XZ")
8112: stepName = "doc.ProfileSets.Add"
8113: ps2 = doc.ProfileSets.Add()
8114: stepName = "ps2.Profiles.Add"
8115: profile3 = ps2.Profiles.Add(plane1)
8116: stepName = "profile3.Lines2d.AddBy2Points"
8117: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1))
8118: stepName = "profile3.Dimensions.Constraint"
8119: profile3.Dimensions.Constraint = False
8120: stepName = "profile3.Dimensions.AddLength"
8121: dimension5 = profile3.Dimensions.AddLength(line4)
8122: stepName = "profile3.Lines2d.AddBy2Points"
8123: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.0, 0), Coordinate(profile3, 0.04, 0.0, 0.0, 1), Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1))
8124: stepName = "profile3.Dimensions.Constraint"
8125: profile3.Dimensions.Constraint = False
8126: stepName = "profile3.Dimensions.AddLength"
8127: dimension7 = profile3.Dimensions.AddLength(line6)
8128: stepName = "profile3.Lines2d.AddBy2Points"
8129: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.0, 0.005, 0), Coordinate(profile3, 0.04, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1))
8130: stepName = "profile3.Dimensions.Constraint"
8131: profile3.Dimensions.Constraint = False
8132: stepName = "profile3.Dimensions.AddLength"
8133: dimension9 = profile3.Dimensions.AddLength(line8)
8134: stepName = "profile3.Lines2d.AddBy2Points"
8135: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.005, 0), Coordinate(profile3, 0.005, 0.0, 0.005, 1), Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1))
8136: stepName = "profile3.Dimensions.Constraint"
8137: profile3.Dimensions.Constraint = False
8138: stepName = "profile3.Dimensions.AddLength"
8139: dimension11 = profile3.Dimensions.AddLength(line10)
8140: stepName = "profile3.Lines2d.AddBy2Points"
8141: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.005, 0.0, 0.03, 0), Coordinate(profile3, 0.005, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1))
8142: stepName = "profile3.Dimensions.Constraint"
8143: profile3.Dimensions.Constraint = False
8144: stepName = "profile3.Dimensions.AddLength"
8145: dimension13 = profile3.Dimensions.AddLength(line12)
8146: stepName = "profile3.Lines2d.AddBy2Points"
8147: line14 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.03, 0), Coordinate(profile3, 0.0, 0.0, 0.03, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8148: stepName = "profile3.Dimensions.Constraint"
8149: profile3.Dimensions.Constraint = False
8150: stepName = "profile3.Dimensions.AddLength"
8151: dimension15 = profile3.Dimensions.AddLength(line14)
8152: stepName = "profile3.Relations2d.AddKeypoint"
8153: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8154: stepName = "profile3.Relations2d.AddKeypoint"
8155: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
8156: stepName = "profile3.Relations2d.AddKeypoint"
8157: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
8158: stepName = "profile3.Relations2d.AddKeypoint"
8159: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8160: stepName = "profile3.Relations2d.AddKeypoint"
8161: profile3.Relations2d.AddKeypoint(line12, 1, line14, 0)
8162: stepName = "profile3.Relations2d.AddFix"
8163: profile3.Relations2d.AddFix(line4)
8164: stepName = "profile3.End"
8165: validation16 = profile3.[End](12)
8166: If CInt(validation16) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation16))
8167: stepName = "profile3.Visible"
8168: profile3.Visible = False
8169: stepName = "helpers.BodyVolume"
8170: volume17 = BodyVolume(doc)
8171: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8172: array166 = TypedArray("Profile", New Object() {profile3})
8173: model = doc.Models.AddFiniteExtrudedProtrusion(1, array166, PlaneSide(plane1, 1, 2), 0.03)
8174: stepName = "helpers.CheckFeature"
8175: CheckFeature(doc, model, volume17, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8176: stepName = "model.ExtrudedProtrusions.Item"
8177: feature18 = model.ExtrudedProtrusions.Item(1)
8178: stepName = "helpers.FaceAt"
8179: face19 = FaceAt(model, 0.025, 0.015, 0.005, 0, 0, 1)
8180: stepName = "doc.RefPlanes.AddParallelByDistance"
8181: plane20 = doc.RefPlanes.AddParallelByDistance(face19, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8182: stepName = "doc.ProfileSets.Add"
8183: ps21 = doc.ProfileSets.Add()
8184: stepName = "ps21.Profiles.Add"
8185: profile22 = ps21.Profiles.Add(plane20)
8186: stepName = "profile22.Holes2d.Add"
8187: point23 = profile22.Holes2d.Add(Coordinate(profile22, 0.025, 0.015, 0.005, 0), Coordinate(profile22, 0.025, 0.015, 0.005, 1))
8188: stepName = "profile22.End"
8189: validation24 = profile22.[End](1)
8190: If CInt(validation24) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation24))
8191: stepName = "profile22.Visible"
8192: profile22.Visible = False
8193: stepName = "doc.HoleDataCollection.Add"
8194: holedata25 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.006, 0.0, 0.0, 0.0, 0.0, 0)
8195: stepName = "helpers.BodyVolume"
8196: volume27 = BodyVolume(doc)
8197: stepName = "model.Holes.AddThroughAll"
8198: hole26 = model.Holes.AddThroughAll(profile22, 1, holedata25)
8199: stepName = "helpers.CheckFeature"
8200: CheckFeature(doc, hole26, volume27, "change", "model.Holes.AddThroughAll", False)
            Case "D06a"
8202: stepName = "helpers.BasePlane"
8203: plane1 = BasePlane(doc, "XY")
8204: stepName = "doc.ProfileSets.Add"
8205: ps2 = doc.ProfileSets.Add()
8206: stepName = "ps2.Profiles.Add"
8207: profile3 = ps2.Profiles.Add(plane1)
8208: stepName = "profile3.Lines2d.AddBy2Points"
8209: line4 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1))
8210: stepName = "profile3.Dimensions.Constraint"
8211: profile3.Dimensions.Constraint = False
8212: stepName = "profile3.Dimensions.AddLength"
8213: dimension5 = profile3.Dimensions.AddLength(line4)
8214: stepName = "profile3.Lines2d.AddBy2Points"
8215: line6 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.0, 0.0, 0), Coordinate(profile3, 0.06, 0.0, 0.0, 1), Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1))
8216: stepName = "profile3.Dimensions.Constraint"
8217: profile3.Dimensions.Constraint = False
8218: stepName = "profile3.Dimensions.AddLength"
8219: dimension7 = profile3.Dimensions.AddLength(line6)
8220: stepName = "profile3.Lines2d.AddBy2Points"
8221: line8 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.06, 0.02, 0.0, 0), Coordinate(profile3, 0.06, 0.02, 0.0, 1), Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1))
8222: stepName = "profile3.Dimensions.Constraint"
8223: profile3.Dimensions.Constraint = False
8224: stepName = "profile3.Dimensions.AddLength"
8225: dimension9 = profile3.Dimensions.AddLength(line8)
8226: stepName = "profile3.Lines2d.AddBy2Points"
8227: line10 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.04, 0.04, 0.0, 0), Coordinate(profile3, 0.04, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1))
8228: stepName = "profile3.Dimensions.Constraint"
8229: profile3.Dimensions.Constraint = False
8230: stepName = "profile3.Dimensions.AddLength"
8231: dimension11 = profile3.Dimensions.AddLength(line10)
8232: stepName = "profile3.Lines2d.AddBy2Points"
8233: line12 = profile3.Lines2d.AddBy2Points(Coordinate(profile3, 0.0, 0.04, 0.0, 0), Coordinate(profile3, 0.0, 0.04, 0.0, 1), Coordinate(profile3, 0.0, 0.0, 0.0, 0), Coordinate(profile3, 0.0, 0.0, 0.0, 1))
8234: stepName = "profile3.Dimensions.Constraint"
8235: profile3.Dimensions.Constraint = False
8236: stepName = "profile3.Dimensions.AddLength"
8237: dimension13 = profile3.Dimensions.AddLength(line12)
8238: stepName = "profile3.Relations2d.AddKeypoint"
8239: profile3.Relations2d.AddKeypoint(line4, 1, line6, 0)
8240: stepName = "profile3.Relations2d.AddKeypoint"
8241: profile3.Relations2d.AddKeypoint(line6, 1, line8, 0)
8242: stepName = "profile3.Relations2d.AddKeypoint"
8243: profile3.Relations2d.AddKeypoint(line8, 1, line10, 0)
8244: stepName = "profile3.Relations2d.AddKeypoint"
8245: profile3.Relations2d.AddKeypoint(line10, 1, line12, 0)
8246: stepName = "profile3.Relations2d.AddFix"
8247: profile3.Relations2d.AddFix(line4)
8248: stepName = "profile3.End"
8249: validation14 = profile3.[End](12)
8250: If CInt(validation14) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation14))
8251: stepName = "profile3.Visible"
8252: profile3.Visible = False
8253: stepName = "helpers.BodyVolume"
8254: volume15 = BodyVolume(doc)
8255: stepName = "doc.Models.AddFiniteExtrudedProtrusion"
8256: array167 = TypedArray("Profile", New Object() {profile3})
8257: model = doc.Models.AddFiniteExtrudedProtrusion(1, array167, PlaneSide(plane1, 2, 2), 0.01)
8258: stepName = "helpers.CheckFeature"
8259: CheckFeature(doc, model, volume15, "add", "doc.Models.AddFiniteExtrudedProtrusion", True)
8260: stepName = "model.ExtrudedProtrusions.Item"
8261: feature16 = model.ExtrudedProtrusions.Item(1)
8262: stepName = "helpers.FaceAt"
8263: face17 = FaceAt(model, 0.02, 0.02, 0.01, 0, 0, 1)
8264: stepName = "doc.RefPlanes.AddParallelByDistance"
8265: plane18 = doc.RefPlanes.AddParallelByDistance(face17, 0, ApiConstant("ReferenceElementConstants", "igNormalSide"))
8266: stepName = "doc.ProfileSets.Add"
8267: ps19 = doc.ProfileSets.Add()
8268: stepName = "ps19.Profiles.Add"
8269: profile20 = ps19.Profiles.Add(plane18)
8270: stepName = "profile20.Holes2d.Add"
8271: point21 = profile20.Holes2d.Add(Coordinate(profile20, 0.02, 0.02, 0.01, 0), Coordinate(profile20, 0.02, 0.02, 0.01, 1))
8272: stepName = "profile20.End"
8273: validation22 = profile20.[End](1)
8274: If CInt(validation22) <> 0 Then Throw New Exception("Profile.End returned " & CStr(validation22))
8275: stepName = "profile20.Visible"
8276: profile20.Visible = False
8277: stepName = "doc.HoleDataCollection.Add"
8278: holedata23 = doc.HoleDataCollection.Add(ApiConstant("FeaturePropertyConstants", "igRegularHole"), 0.01, 0.0, 0.0, 0.0, 0.0, 0)
8279: stepName = "helpers.BodyVolume"
8280: volume25 = BodyVolume(doc)
8281: stepName = "model.Holes.AddThroughAll"
8282: hole24 = model.Holes.AddThroughAll(profile20, 1, holedata23)
8283: stepName = "helpers.CheckFeature"
8284: CheckFeature(doc, hole24, volume25, "change", "model.Holes.AddThroughAll", False)
            Case Else
8286: Throw New Exception("No emitted design: " & id)
        End Select
        Catch ex As Exception
8289: If flangeDiagnosticText <> "" Then LogMessage(id & ": " & flangeDiagnosticText)
8290: If Not ex.Data.Contains("FixtureLine") Then ex.Data("FixtureLine") = Erl()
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
8301: Return ConvertLibrary(DirectCast(library, System.Runtime.InteropServices.ComTypes.ITypeLib))
    End Function
    Public Shared Function ConvertLibrary(ByVal library As System.Runtime.InteropServices.ComTypes.ITypeLib) As System.Reflection.Assembly
8304: Dim name As String = System.Runtime.InteropServices.Marshal.GetTypeLibName(library)
8305: If Cache.ContainsKey(name) Then Return Cache(name)
8306: Dim converter As New System.Runtime.InteropServices.TypeLibConverter()
8307: Dim result As System.Reflection.Assembly = converter.ConvertTypeLibToAssembly(library, "Interop." & name & ".dll", System.Runtime.InteropServices.TypeLibImporterFlags.None, New InteropSink(), Nothing, Nothing, "Interop." & name, Nothing)
        Cache.Add(name, result)
8309: Return result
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
